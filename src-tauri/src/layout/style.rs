use super::*;

/// Reads `xl/styles.xml`: the `cellXfs` table, the `borders` it points into, and
/// the `fonts` those point into.
pub fn read_styles<R: Read + Seek>(zip: &mut ZipArchive<R>, theme: &[Option<String>]) -> Styles {
    let Ok(xml) = read_entry(zip, "xl/styles.xml") else {
        return Styles::default();
    };
    // The palette is written at the end of the part, so it is read before the
    // walk rather than discovered by it.
    let indexed = indexed_palette(&xml);
    let mut styles = parse_styles(
        &xml,
        Palette {
            theme,
            indexed: &indexed,
        },
    );
    styles.indexed = indexed;
    styles
}

/// Walks `xl/styles.xml` — the split that lets the walk be tested on a string.
pub fn parse_styles(xml: &str, palette: Palette) -> Styles {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut styles = Styles::default();

    let mut in_borders = false;
    let mut in_fonts = false;
    let mut in_fills = false;
    let mut in_num_fmts = false;
    let mut in_cell_xfs = false;
    let mut in_named_xfs = false;
    let mut border: Option<CellBorder> = None;
    let mut edge: Option<Side> = None;
    let mut font: Option<FontInfo> = None;
    let mut fill: Option<String> = None;
    let mut fill_pattern: Option<&'static str> = None;
    let mut fill_fg: Option<String> = None;
    let mut fill_bg: Option<String> = None;
    let mut xf: Option<Xf> = None;
    let mut named_xf: Option<Xf> = None;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"borders" => in_borders = true,
                b"border" if in_borders => {
                    border = Some(CellBorder {
                        diagonal_up: flag_attr(&element, b"diagonalUp").unwrap_or(false),
                        diagonal_down: flag_attr(&element, b"diagonalDown").unwrap_or(false),
                        ..CellBorder::default()
                    })
                }
                b"left" | b"right" | b"top" | b"bottom" | b"diagonal" if in_borders => {
                    edge = set_edge(&element, border.as_mut(), element.local_name().as_ref());
                }
                b"color" if in_borders => color_edge(&element, border.as_mut(), edge, palette),
                // A solid `<patternFill>` paints its `fgColor`; gradients and
                // the stock none/gray125 entries have no flat colour to show.
                b"fills" => in_fills = true,
                b"fill" if in_fills => {
                    fill = None;
                    fill_pattern = None;
                    fill_fg = None;
                    fill_bg = None;
                }
                b"patternFill" if in_fills => {
                    fill_pattern = attr(&element, b"patternType").and_then(|kind| pattern_kind(&kind));
                }
                b"fgColor" if in_fills => {
                    // A solid fill paints its `fgColor`; a pattern draws it as
                    // the hatch colour over `bgColor`.
                    fill_fg = color_of(&element, palette);
                    if fill_pattern == Some("solid") {
                        fill = fill_fg.clone();
                    }
                }
                b"bgColor" if in_fills => fill_bg = color_of(&element, palette),
                b"fonts" => in_fonts = true,
                b"numFmts" => in_num_fmts = true,
                b"numFmt" if in_num_fmts => record_num_format(&element, &mut styles),
                b"font" if in_fonts => font = Some(FontInfo::default()),
                b"b" | b"i" | b"u" | b"strike" if in_fonts => read_font_prop(&element, font.as_mut()),
                b"vertAlign" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.vert_align = match attr(&element, b"val").as_deref() {
                            Some("superscript") => Some("superscript"),
                            Some("subscript") => Some("subscript"),
                            _ => None,
                        };
                    }
                }
                b"sz" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.size_pt = num_attr(&element, b"val");
                    }
                }
                b"name" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.name = attr(&element, b"val");
                    }
                }
                b"color" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.color = color_of(&element, palette);
                    }
                }
                b"cellStyleXfs" => in_named_xfs = true,
                b"cellXfs" => in_cell_xfs = true,
                b"xf" if in_cell_xfs => xf = Some(new_xf(&element)),
                // A named style's own entry, which a cell format inherits from.
                // Its properties are read the same way; only where they land
                // differs.
                b"xf" if in_named_xfs => named_xf = Some(new_xf(&element)),
                b"alignment" if in_cell_xfs => {
                    if let Some(slot) = xf.as_mut() {
                        read_alignment(&element, &mut slot.align);
                    }
                }
                b"alignment" if in_named_xfs => {
                    if let Some(slot) = named_xf.as_mut() {
                        read_alignment(&element, &mut slot.align);
                    }
                }
                _ => {}
            },
            Ok(Event::Empty(element)) => match element.local_name().as_ref() {
                // A self-closing element has no colour child to wait for.
                b"border" if in_borders => styles.borders.push(border.take().filter(|b| {
                    b.top.is_some()
                        || b.right.is_some()
                        || b.bottom.is_some()
                        || b.left.is_some()
                        || b.diagonal.is_some()
                })),
                b"left" | b"right" | b"top" | b"bottom" | b"diagonal" if in_borders => {
                    set_edge(&element, border.as_mut(), element.local_name().as_ref());
                }
                // Excel writes the colour self-closing, e.g. `<color rgb="FF000000"/>`.
                b"color" if in_borders => color_edge(&element, border.as_mut(), edge, palette),
                b"fill" if in_fills => styles.fills.push(None),
                b"patternFill" if in_fills => {
                    fill_pattern = attr(&element, b"patternType").and_then(|kind| pattern_kind(&kind));
                }
                b"fgColor" if in_fills => {
                    fill_fg = color_of(&element, palette);
                    if fill_pattern == Some("solid") {
                        fill = fill_fg.clone();
                    }
                }
                b"bgColor" if in_fills => fill_bg = color_of(&element, palette),
                b"font" if in_fonts => styles.fonts.push(FontInfo::default()),
                b"numFmt" if in_num_fmts => record_num_format(&element, &mut styles),
                b"b" | b"i" | b"u" | b"strike" if in_fonts => read_font_prop(&element, font.as_mut()),
                b"vertAlign" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.vert_align = match attr(&element, b"val").as_deref() {
                            Some("superscript") => Some("superscript"),
                            Some("subscript") => Some("subscript"),
                            _ => None,
                        };
                    }
                }
                b"sz" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.size_pt = num_attr(&element, b"val");
                    }
                }
                b"name" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.name = attr(&element, b"val");
                    }
                }
                // Excel writes font colours self-closing too.
                b"color" if in_fonts => {
                    if let Some(slot) = font.as_mut() {
                        slot.color = color_of(&element, palette);
                    }
                }
                b"xf" if in_cell_xfs => styles.xfs.push(new_xf(&element)),
                b"xf" if in_named_xfs => styles.style_xfs.push(new_xf(&element)),
                b"alignment" if in_cell_xfs => {
                    if let Some(slot) = xf.as_mut() {
                        read_alignment(&element, &mut slot.align);
                    }
                }
                b"alignment" if in_named_xfs => {
                    if let Some(slot) = named_xf.as_mut() {
                        read_alignment(&element, &mut slot.align);
                    }
                }
                _ => {}
            },
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"borders" => in_borders = false,
                // The stock entry has a `<left/>`-style placeholder for every
                // side; normalise it to "no border" rather than a border with
                // four empty edges.
                b"border" if in_borders => styles.borders.push(border.take().filter(|b| {
                    b.top.is_some()
                        || b.right.is_some()
                        || b.bottom.is_some()
                        || b.left.is_some()
                        || b.diagonal.is_some()
                })),
                b"left" | b"right" | b"top" | b"bottom" | b"diagonal" if in_borders => edge = None,
                b"fonts" => in_fonts = false,
                b"numFmts" => in_num_fmts = false,
                b"fills" => in_fills = false,
                b"fill" if in_fills => {
                    let spec = match fill_pattern.take() {
                        Some("solid") => fill.take().map(FillSpec::Solid),
                        Some(kind) => Some(FillSpec::Pattern(CellPattern {
                            kind,
                            // A file that leaves the colours out means Excel's
                            // automatic pair: black hatch on white.
                            fg: fill_fg.take().unwrap_or_else(|| "#000000".to_owned()),
                            bg: fill_bg.take().unwrap_or_else(|| "#FFFFFF".to_owned()),
                        })),
                        None => None,
                    };
                    fill = None;
                    fill_fg = None;
                    fill_bg = None;
                    styles.fills.push(spec);
                }
                b"font" if in_fonts => styles.fonts.push(font.take().unwrap_or_default()),
                b"cellStyleXfs" => in_named_xfs = false,
                b"cellXfs" => in_cell_xfs = false,
                b"xf" if in_cell_xfs => {
                    if let Some(slot) = xf.take() {
                        styles.xfs.push(slot);
                    }
                }
                b"xf" if in_named_xfs => {
                    if let Some(slot) = named_xf.take() {
                        styles.style_xfs.push(slot);
                    }
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    // The `dxfs` are what the sheet's conditional formats paint, and they are
    // read in a walk of their own: a differential format is its own small schema,
    // and folding it into this one would mean carrying its state through every
    // branch above.
    styles.dxfs = crate::cond::dxfs(xml, palette);
    styles
}

#[derive(Clone, Copy, PartialEq)]
pub enum Side {
    Top,
    Right,
    Bottom,
    Left,
    Diagonal,
}

/// `<numFmt numFmtId="164" formatCode="..."/>` — a format the workbook defines
/// itself, such as a Japanese date.
pub fn record_num_format(element: &BytesStart, styles: &mut Styles) {
    if let (Some(id), Some(code)) = (
        attr(element, b"numFmtId").and_then(|v| v.parse::<u32>().ok()),
        attr(element, b"formatCode"),
    ) {
        styles.num_formats.insert(id, code);
    }
}

/// An `apply…` flag, kept as `None` when the file writes no such attribute —
/// which is not the same as writing one that is off.
pub fn flag_attr(element: &BytesStart, name: &[u8]) -> Option<bool> {
    attr(element, name).map(|value| value == "1" || value == "true")
}

/// `<b/>`, `<i/>`, `<strike/>` and `<u val="…"/>` — the font properties whose
/// mere presence means "on" and whose `val` can say otherwise.
///
/// 44 of 60 workbooks in the corpus use `<i/>` and 42 use `<u/>`, and neither
/// was read: every italic and every underlined cell drew plain. `val` is
/// spelled out only to turn one *off* or to pick the double line, so the
/// default is on.
pub fn read_font_prop(element: &BytesStart, font: Option<&mut FontInfo>) {
    let Some(font) = font else { return };
    match element.local_name().as_ref() {
        b"b" | b"i" | b"strike" => {
            let on = !matches!(attr(element, b"val").as_deref(), Some("0" | "false"));
            match element.local_name().as_ref() {
                b"b" => font.bold = on,
                b"i" => font.italic = on,
                _ => font.strike = on,
            }
        }
        b"u" => {
            // The two accounting forms are the same one and two rules as
            // `single`/`double`, but Excel draws them across the whole cell
            // rather than under the text, and 0.0375 em lower — measured off
            // `CopyPicture` in `fonts-deco.xlsx`.
            let value = attr(element, b"val");
            font.underline = match value.as_deref() {
                Some("none") => None,
                Some("double" | "doubleAccounting") => Some("double"),
                _ => Some("single"),
            };
            font.accounting = matches!(value.as_deref(), Some("singleAccounting" | "doubleAccounting"));
        }
        _ => {}
    }
}

pub fn new_xf(element: &BytesStart) -> Xf {
    Xf {
        align: Align::default(),
        border_id: attr(element, b"borderId")
            .and_then(|v| v.parse::<usize>().ok())
            .unwrap_or(0),
        font_id: attr(element, b"fontId")
            .and_then(|v| v.parse::<usize>().ok())
            .unwrap_or(0),
        fill_id: attr(element, b"fillId")
            .and_then(|v| v.parse::<usize>().ok())
            .unwrap_or(0),
        num_fmt_id: attr(element, b"numFmtId")
            .and_then(|v| v.parse::<u32>().ok())
            .unwrap_or(0),
        style_id: attr(element, b"xfId")
            .and_then(|v| v.parse::<usize>().ok())
            .unwrap_or(0),
        apply_font: flag_attr(element, b"applyFont"),
        apply_fill: flag_attr(element, b"applyFill"),
        apply_border: flag_attr(element, b"applyBorder"),
        apply_number: flag_attr(element, b"applyNumberFormat"),
        apply_align: flag_attr(element, b"applyAlignment"),
    }
}

/// The built-in formats that carry a date or time. The rest are numeric or
/// plain, and are left to the default rendering.
pub fn builtin_date_format(id: u32) -> Option<String> {
    builtin_date_format_for(reader_locale(), id)
}

/// The ids 27–36 and 50–58 carry no code in the file: every language's Excel
/// fills them in its own way, and the standard lists one column per language.
/// The table here is ECMA-376 Part 4's. The Japanese column was also measured
/// against a workbook Excel itself saved (2026-12), where `m"月"d"日"` came
/// back as id 56, `yyyy"年"m"月"d"日"` as 31 and `yyyy"年"m"月"` as 55.
pub fn builtin_date_format_for(locale: ReaderLocale, id: u32) -> Option<String> {
    let code = match id {
        // The same in every language's table.
        14 => return Some(short_date().to_owned()),
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => return Some(format!("{} h:mm", short_date())),
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        _ => locale_date_format(locale, id)?,
    };
    Some(code.to_owned())
}

pub fn locale_date_format(locale: ReaderLocale, id: u32) -> Option<&'static str> {
    let code = match locale {
        // English has no column of its own; it keeps the Japanese readings.
        ReaderLocale::Japanese | ReaderLocale::English => match id {
            27 | 36 | 50 | 57 => "[$-411]ge.m.d",
            28 | 29 | 51 | 54 | 58 => "[$-411]ggge\"年\"m\"月\"d\"日\"",
            30 => "m/d/yy",
            31 => "yyyy\"年\"m\"月\"d\"日\"",
            32 => "h\"時\"mm\"分\"",
            33 => "h\"時\"mm\"分\"ss\"秒\"",
            34 | 52 | 55 => "yyyy\"年\"m\"月\"",
            35 | 53 | 56 => "m\"月\"d\"日\"",
            _ => return None,
        },
        ReaderLocale::SimplifiedChinese => match id {
            27 | 36 | 50 | 52 | 57 => "yyyy\"年\"m\"月\"",
            28 | 29 | 51 | 53 | 54 | 58 => "m\"月\"d\"日\"",
            30 => "m-d-yy",
            31 => "yyyy\"年\"m\"月\"d\"日\"",
            32 => "h\"时\"mm\"分\"",
            33 => "h\"时\"mm\"分\"ss\"秒\"",
            34 | 55 => "上午/下午h\"时\"mm\"分\"",
            35 | 56 => "上午/下午h\"时\"mm\"分\"ss\"秒\"",
            _ => return None,
        },
        ReaderLocale::TraditionalChinese => match id {
            27 | 36 | 50 | 57 => "[$-404]e/m/d",
            28 | 29 | 51 | 54 | 58 => "[$-404]e\"年\"m\"月\"d\"日\"",
            30 => "m/d/yy",
            31 => "yyyy\"年\"m\"月\"d\"日\"",
            32 => "hh\"時\"mm\"分\"",
            33 => "hh\"時\"mm\"分\"ss\"秒\"",
            34 | 52 | 55 => "上午/下午hh\"時\"mm\"分\"",
            35 | 53 | 56 => "上午/下午hh\"時\"mm\"分\"ss\"秒\"",
            _ => return None,
        },
        ReaderLocale::Korean => match id {
            27 | 36 | 50 | 57 => "yyyy\"年\" mm\"月\" dd\"日\"",
            28 | 29 | 51 | 54 | 58 => "mm-dd",
            30 => "mm-dd-yy",
            31 => "yyyy\"년\" mm\"월\" dd\"일\"",
            32 => "h\"시\" mm\"분\"",
            33 => "h\"시\" mm\"분\" ss\"초\"",
            34 | 35 | 52 | 53 | 55 | 56 => "yyyy-mm-dd",
            _ => return None,
        },
    };
    Some(code)
}

/// The language whose column of the locale-dependent built-in ids is read,
/// and whose weekday names `aaa` prints.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum ReaderLocale {
    Japanese,
    SimplifiedChinese,
    TraditionalChinese,
    Korean,
    English,
}

pub static READER_LOCALE: OnceLock<ReaderLocale> = OnceLock::new();

/// The reader's language, as a BCP-47 tag. Any `zh` with a traditional-script
/// subtag is read as Taiwan's table, any other `zh` as the mainland one. A
/// language the standard's table does not cover is English: its date ids keep
/// the Japanese readings (these ids only appear in East Asian workbooks, and a
/// date beats a serial), but its weekday names are its own.
pub fn reader_locale_from_tag(tag: &str) -> ReaderLocale {
    let tag = tag.to_ascii_lowercase();
    if tag.starts_with("zh") {
        if tag.contains("-tw") || tag.contains("-hk") || tag.contains("-mo") || tag.contains("hant") {
            ReaderLocale::TraditionalChinese
        } else {
            ReaderLocale::SimplifiedChinese
        }
    } else if tag.starts_with("ko") {
        ReaderLocale::Korean
    } else if tag.starts_with("ja") {
        ReaderLocale::Japanese
    } else {
        ReaderLocale::English
    }
}

/// Records the reader's language. First caller wins, like the short date.
pub fn set_reader_locale(locale: ReaderLocale) {
    let _ = READER_LOCALE.set(locale);
}

pub fn reader_locale() -> ReaderLocale {
    READER_LOCALE.get().copied().unwrap_or(ReaderLocale::Japanese)
}

/// The built-in formats that carry a number. The currency, scientific and
/// fraction ids are left to the default rendering: their symbols and shapes
/// depend on the reader's machine.
pub fn builtin_number_format(id: u32) -> Option<String> {
    Some(match id {
        1 => "0".to_owned(),
        2 => "0.00".to_owned(),
        3 => "#,##0".to_owned(),
        4 => "#,##0.00".to_owned(),
        9 => "0%".to_owned(),
        10 => "0.00%".to_owned(),
        11 => "0.00E+00".to_owned(),
        12 => "# ?/?".to_owned(),
        13 => "# ??/??".to_owned(),
        37 => "#,##0 ;(#,##0)".to_owned(),
        38 => "#,##0 ;[Red](#,##0)".to_owned(),
        39 => "#,##0.00;(#,##0.00)".to_owned(),
        40 => "#,##0.00;[Red](#,##0.00)".to_owned(),
        48 => "##0.0E+0".to_owned(),
        _ => return None,
    })
}

/// The reader's own short date, as a format pattern.
///
/// The built-in short-date formats (14 and 22) carry no code in the file: Excel
/// fills them in from the machine it runs on, so the same cell reads
/// `2026/10/26` on a Japanese Windows and `10/26/2026` on an American one.
/// Nothing in the workbook says which, and this side cannot ask — the webview
/// knows the reader's locale, so it hands the pattern over once at startup
/// (`set_short_date`) and the parser uses it from then on.
pub static SHORT_DATE: OnceLock<String> = OnceLock::new();

/// Records the reader's short date. First caller wins: the locale does not
/// change under a running app, and a second one would only mean the sheets
/// already parsed and the ones to come disagreed.
pub fn set_short_date(pattern: String) {
    let _ = SHORT_DATE.set(pattern);
}

pub fn short_date() -> &'static str {
    SHORT_DATE.get().map(String::as_str).unwrap_or("m/d/yyyy")
}

/// Records one side's style and returns which side is open, so a nested
/// `<color>` knows where to land.
pub fn set_edge(element: &BytesStart, border: Option<&mut CellBorder>, name: &[u8]) -> Option<Side> {
    let side = match name {
        b"top" => Side::Top,
        b"right" => Side::Right,
        b"bottom" => Side::Bottom,
        b"left" => Side::Left,
        b"diagonal" => Side::Diagonal,
        _ => return None,
    };
    let border = border?;
    let edge = attr(element, b"style").and_then(|name| edge_style(&name));
    let slot = match side {
        Side::Top => &mut border.top,
        Side::Right => &mut border.right,
        Side::Bottom => &mut border.bottom,
        Side::Left => &mut border.left,
        Side::Diagonal => &mut border.diagonal,
    };
    *slot = edge;
    Some(side)
}

pub fn color_edge(element: &BytesStart, border: Option<&mut CellBorder>, side: Option<Side>, palette: Palette) {
    let (Some(border), Some(side)) = (border, side) else {
        return;
    };
    let Some(color) = color_of(element, palette) else {
        return;
    };
    let slot = match side {
        Side::Top => &mut border.top,
        Side::Right => &mut border.right,
        Side::Bottom => &mut border.bottom,
        Side::Left => &mut border.left,
        Side::Diagonal => &mut border.diagonal,
    };
    if let Some(edge) = slot.as_mut() {
        edge.color = Some(color);
    }
}

/// `<patternFill patternType>` reduced to the names the renderer has tiles for.
/// `none` and anything unknown paint nothing.
pub fn pattern_kind(name: &str) -> Option<&'static str> {
    Some(match name {
        "solid" => "solid",
        "lightGray" => "lightGray",
        "mediumGray" => "mediumGray",
        "darkGray" => "darkGray",
        "gray125" => "gray125",
        "gray0625" => "gray0625",
        "darkHorizontal" => "darkHorizontal",
        "darkVertical" => "darkVertical",
        "darkDown" => "darkDown",
        "darkUp" => "darkUp",
        "darkGrid" => "darkGrid",
        "darkTrellis" => "darkTrellis",
        "lightHorizontal" => "lightHorizontal",
        "lightVertical" => "lightVertical",
        "lightDown" => "lightDown",
        "lightUp" => "lightUp",
        "lightGrid" => "lightGrid",
        "lightTrellis" => "lightTrellis",
        _ => return None,
    })
}

/// Excel's border names reduced to a CSS style, a width and a precedence rank.
/// The rank follows Excel's own ordering so the heavier of two shared edges wins.
pub fn edge_style(name: &str) -> Option<BorderEdge> {
    // The pattern names are the file's own; the renderer turns each into the
    // dash array measured off `CopyPicture` at 1:1 (`border-styles.xlsx`).
    // Collapsing the dot variants onto "dashed" drew six of the thirteen styles
    // as the same line.
    let (line, width, rank) = match name {
        // Excel's hairline is a dotted rule, not a thin solid one: a 1:1
        // CopyPicture of a hair-bordered row shows 1 px dots with 1 px gaps.
        "hair" => ("hair", 1, 1),
        "dotted" => ("dotted", 1, 2),
        "dashed" => ("dashed", 1, 3),
        "thin" => ("solid", 1, 4),
        "mediumDashed" => ("mediumDashed", 2, 5),
        "dashDot" => ("dashDot", 1, 6),
        "mediumDashDot" => ("mediumDashDot", 2, 7),
        "dashDotDot" => ("dashDotDot", 1, 8),
        "medium" => ("solid", 2, 9),
        "mediumDashDotDot" => ("mediumDashDotDot", 2, 10),
        "slantDashDot" => ("slantDashDot", 1, 11),
        "thick" => ("solid", 3, 12),
        "double" => ("double", 3, 13),
        _ => return None,
    };
    Some(BorderEdge {
        line,
        width,
        rank,
        color: None,
    })
}

/// `FF000000` (ARGB) or `000000` (RGB) to `#000000`.
///
/// The hex digits are validated: `sysClr` carries a *name* in `val`, and
/// "window" is six characters long, so a length check alone would happily
/// accept it and produce a colour that is not one.
pub fn parse_color(value: &str) -> Option<String> {
    let hex = value.trim().trim_start_matches('#');
    if !hex.chars().all(|c| c.is_ascii_hexdigit()) {
        return None;
    }
    match hex.len() {
        8 => Some(format!("#{}", &hex[2..])),
        6 => Some(format!("#{hex}")),
        _ => None,
    }
}

/// The twelve `<a:clrScheme>` entries, keyed by their role name.
pub fn read_theme<R: Read + Seek>(zip: &mut ZipArchive<R>) -> HashMap<String, String> {
    let Ok(xml) = read_entry(zip, "xl/theme/theme1.xml") else {
        return HashMap::new();
    };
    parse_theme(&xml)
}

/// The faces a theme's font scheme names, keyed the way a drawing refers to
/// them: `mn-lt`, `mn-ea`, `mj-lt`, `mj-ea`.
///
/// An east asian slot left empty means "whatever the latin one is" — which is
/// how a stock Office theme reads, since it says nothing about Japanese at all
/// — so that fallback is filled in here rather than left for every reader.
pub fn read_theme_fonts<R: Read + Seek>(zip: &mut ZipArchive<R>) -> HashMap<String, String> {
    let mut fonts = HashMap::new();
    let Ok(xml) = read_entry(zip, "xl/theme/theme1.xml") else {
        return fonts;
    };
    let mut reader = XmlReader::from_str(&xml);
    let mut buf = Vec::new();
    // Which of the two schemes is open — `mj` or `mn` — and the latin face it
    // named, which an empty east asian slot falls back to.
    let mut scheme: Option<&str> = None;
    let mut latin: Option<String> = None;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"majorFont" => {
                        scheme = Some("mj");
                        latin = None;
                    }
                    b"minorFont" => {
                        scheme = Some("mn");
                        latin = None;
                    }
                    // Only the scheme's own face counts: the per-script ones
                    // that follow carry their face as an attribute.
                    b"latin" if scheme.is_some() && latin.is_none() => {
                        if let Some(face) = attr(&element, b"typeface").filter(|f| !f.is_empty()) {
                            fonts.insert(format!("{}-lt", scheme.unwrap_or_default()), face.clone());
                            latin = Some(face);
                        }
                    }
                    b"ea" if scheme.is_some() => {
                        if let Some(face) = attr(&element, b"typeface").filter(|f| !f.is_empty()) {
                            fonts.insert(format!("{}-ea", scheme.unwrap_or_default()), face);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(element)) if matches!(element.local_name().as_ref(), b"majorFont" | b"minorFont") => {
                if let (Some(scheme), Some(latin)) = (scheme, latin.take()) {
                    fonts.entry(format!("{scheme}-ea")).or_insert(latin);
                }
                scheme = None;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    fonts
}

/// One colour transform inside a theme fill style's gradient stop, kept as the
/// file spells it (`tint`, `shade`, `lumMod`, …) with its value as a fraction.
#[derive(Clone, Debug)]
pub struct ColorMod {
    pub name: String,
    pub value: f64,
}

/// One stop of a theme fill style's gradient: where it sits across the shape
/// and the transforms applied to the shape's referenced colour to make it.
#[derive(Clone, Debug, Default)]
pub struct ThemeStop {
    /// 0 to 1 across the shape.
    pub pos: f64,
    pub mods: Vec<ColorMod>,
}

/// One entry of the theme's `fillStyleLst`, which a shape's `fillRef idx="n"`
/// counts into. No stops means a solid fill: the referenced colour goes in as
/// it is.
#[derive(Clone, Debug, Default)]
pub struct ThemeFill {
    pub stops: Vec<ThemeStop>,
    /// Degrees clockwise from pointing right.
    pub angle: f64,
}

/// The theme's `fillStyleLst` entries, in the order `fillRef idx` counts them.
/// A shape that names a style and no fill of its own takes its gradient stops
/// from here, with the referenced colour standing in for `phClr`.
pub fn read_theme_fills<R: Read + Seek>(zip: &mut ZipArchive<R>) -> Vec<ThemeFill> {
    let Ok(xml) = read_entry(zip, "xl/theme/theme1.xml") else {
        return Vec::new();
    };
    parse_theme_fills(&xml)
}

pub fn parse_theme_fills(xml: &str) -> Vec<ThemeFill> {
    struct Walk {
        inside: bool,
        stack: Vec<Vec<u8>>,
        fills: Vec<ThemeFill>,
        grad: Option<ThemeFill>,
        stop: Option<ThemeStop>,
    }
    impl Walk {
        fn see(&mut self, element: &BytesStart) {
            let name = element.local_name();
            let name = name.as_ref();
            let parent = self.stack.last().map(Vec::as_slice).unwrap_or(b"");
            match name {
                b"fillStyleLst" => self.inside = true,
                b"solidFill" if self.inside && parent == b"fillStyleLst" => {
                    self.fills.push(ThemeFill::default());
                }
                b"gradFill" if self.inside && parent == b"fillStyleLst" => {
                    self.grad = Some(ThemeFill::default());
                }
                b"gs" if self.grad.is_some() && parent == b"gsLst" => {
                    self.stop = Some(ThemeStop {
                        pos: num_attr(element, b"pos").unwrap_or(0.0) / 100_000.0,
                        mods: Vec::new(),
                    });
                }
                b"lin" if self.grad.is_some() => {
                    if let Some(grad) = self.grad.as_mut() {
                        grad.angle = num_attr(element, b"ang").unwrap_or(0.0) / 60_000.0;
                    }
                }
                b"tint" | b"shade" | b"lumMod" | b"lumOff" | b"satMod" | b"satOff" | b"alpha"
                    if parent == b"schemeClr" =>
                {
                    if let (Some(stop), Some(value)) = (self.stop.as_mut(), num_attr(element, b"val")) {
                        stop.mods.push(ColorMod {
                            name: String::from_utf8_lossy(name).into_owned(),
                            value: value / 100_000.0,
                        });
                    }
                }
                _ => {}
            }
        }
    }

    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut walk = Walk {
        inside: false,
        stack: Vec::new(),
        fills: Vec::new(),
        grad: None,
        stop: None,
    };
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) => {
                let name = element.local_name().as_ref().to_vec();
                walk.see(&element);
                walk.stack.push(name);
            }
            // A container is never written empty here; the leaves that are
            // (solidFill, lin, a colour transform) are all read the same.
            Ok(Event::Empty(element)) => walk.see(&element),
            Ok(Event::End(element)) => {
                let name = element.local_name().as_ref().to_vec();
                match name.as_slice() {
                    b"gs" => {
                        if let (Some(stop), Some(grad)) = (walk.stop.take(), walk.grad.as_mut()) {
                            grad.stops.push(stop);
                        }
                    }
                    b"gradFill" => {
                        if let Some(grad) = walk.grad.take() {
                            walk.fills.push(grad);
                        }
                    }
                    b"fillStyleLst" => walk.inside = false,
                    _ => {}
                }
                if walk.stack.last() == Some(&name) {
                    walk.stack.pop();
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    walk.fills
}

/// The theme's `lnStyleLst` widths, in pixels, which a shape's `lnRef idx="n"`
/// indexes. Excel's own theme ships 0.5pt, 1pt and 1.5pt, but a document may
/// carry its own theme.
pub fn read_line_widths<R: Read + Seek>(zip: &mut ZipArchive<R>) -> Vec<f64> {
    let Ok(xml) = read_entry(zip, "xl/theme/theme1.xml") else {
        return Vec::new();
    };
    let mut reader = XmlReader::from_str(&xml);
    let mut buf = Vec::new();
    let mut inside = false;
    let mut widths = Vec::new();

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"lnStyleLst" => inside = true,
                    b"ln" if inside => {
                        // Line weights are EMU, like every other length here.
                        // `points_to_px` would round 1pt to a whole pixel, which
                        // is too coarse for a line that is drawn to be looked at.
                        if let Some(width) = num_attr(&element, b"w") {
                            widths.push(width / 9525.0);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(element)) if element.local_name().as_ref() == b"lnStyleLst" => {
                inside = false;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    widths
}

pub fn parse_theme(xml: &str) -> HashMap<String, String> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut scheme = HashMap::new();
    let mut slot: Option<String> = None;
    let mut in_scheme = false;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            // `<a:dk1>` opens a slot; the colour element inside it fills it.
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                let name = String::from_utf8_lossy(element.local_name().as_ref()).into_owned();
                if name == "clrScheme" {
                    in_scheme = true;
                    continue;
                }
                if !in_scheme {
                    continue;
                }
                // `val` is a hex colour on srgbClr but a system *name* on
                // sysClr, where the literal lives in `lastClr` instead.
                let value = match name.as_str() {
                    "srgbClr" => attr(&element, b"val"),
                    "sysClr" => attr(&element, b"lastClr"),
                    _ => None,
                };
                match value.as_deref().and_then(parse_color) {
                    Some(hex) => {
                        if let Some(role) = slot.take() {
                            scheme.insert(role, hex);
                        }
                    }
                    None if name != "srgbClr" && name != "sysClr" && slot.is_none() => {
                        slot = Some(name);
                    }
                    None => {}
                }
            }
            Ok(Event::End(element)) => {
                let name = String::from_utf8_lossy(element.local_name().as_ref()).into_owned();
                if name == "clrScheme" {
                    in_scheme = false;
                } else if slot.as_deref() == Some(name.as_str()) {
                    slot = None;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    scheme
}

/// Resolves a `<color …/>` however it names its colour: `rgb`, `theme`,
/// `indexed`, or `auto`. The theme and indexed forms are what real documents
/// lean on, and reading only `rgb` left most of their colours unresolved.
pub fn color_of(element: &BytesStart, palette: Palette) -> Option<String> {
    if let Some(rgb) = attr(element, b"rgb").as_deref().and_then(parse_color) {
        return Some(tint(rgb, attr(element, b"tint")));
    }
    if attr(element, b"auto").is_some_and(|value| value == "1" || value == "true") {
        return Some(BLACK.to_owned());
    }
    if let Some(index) = attr(element, b"theme").and_then(|v| v.parse::<usize>().ok()) {
        return match palette.theme.get(index).and_then(|slot| slot.clone()) {
            Some(base) => Some(tint(base, attr(element, b"tint"))),
            // Without a parsed theme, slot 1 is the text colour and 0 the page —
            // and the tint applies to those two just the same.
            None => match index {
                1 => Some(tint(BLACK.to_owned(), attr(element, b"tint"))),
                0 => Some(tint(WHITE.to_owned(), attr(element, b"tint"))),
                _ => None,
            },
        };
    }
    if let Some(index) = attr(element, b"indexed").and_then(|v| v.parse::<usize>().ok()) {
        if let Some(color) = palette.indexed.get(index).and_then(|slot| slot.clone()) {
            return Some(color);
        }
        return match index {
            i if i < INDEXED.len() => Some(format!("#{}", INDEXED[i])),
            64 => Some(BLACK.to_owned()),
            65 => Some(WHITE.to_owned()),
            _ => None,
        };
    }
    None
}

/// Excel lightens or darkens a colour by walking its HSL luminance.
///
/// The drawing parser needs the same arithmetic: `<a:tint>` means exactly this.
pub fn tint(hex: String, tint: Option<String>) -> String {
    let Some(tint) = tint.and_then(|value| value.parse::<f64>().ok()) else {
        return hex;
    };
    if tint == 0.0 || hex.len() != 7 {
        return hex;
    }

    let channel = |range: std::ops::Range<usize>| u8::from_str_radix(&hex[range], 16).unwrap_or(0) as f64 / 255.0;
    let (r, g, b) = (channel(1..3), channel(3..5), channel(5..7));

    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let mut l = (max + min) / 2.0;
    let delta = max - min;
    let s = if delta == 0.0 {
        0.0
    } else {
        delta / (1.0 - (2.0 * l - 1.0).abs())
    };
    let mut h = if delta == 0.0 {
        0.0
    } else if max == r {
        60.0 * (((g - b) / delta) % 6.0)
    } else if max == g {
        60.0 * ((b - r) / delta + 2.0)
    } else {
        60.0 * ((r - g) / delta + 4.0)
    };
    h = ((h % 360.0) + 360.0) % 360.0;

    l = if tint < 0.0 {
        l * (1.0 + tint)
    } else {
        l * (1.0 - tint) + tint
    };

    let c = (1.0 - (2.0 * l - 1.0).abs()) * s;
    let x = c * (1.0 - (((h / 60.0) % 2.0) - 1.0).abs());
    let m = l - c / 2.0;
    let (r1, g1, b1) = match h as u32 / 60 {
        0 => (c, x, 0.0),
        1 => (x, c, 0.0),
        2 => (0.0, c, x),
        3 => (0.0, x, c),
        4 => (x, 0.0, c),
        _ => (c, 0.0, x),
    };
    let byte = |value: f64| ((value + m) * 255.0).round().clamp(0.0, 255.0) as u8;
    format!("#{:02X}{:02X}{:02X}", byte(r1), byte(g1), byte(b1))
}

pub fn read_alignment(element: &BytesStart, slot: &mut Align) {
    if let Some(value) = attr(element, b"horizontal") {
        slot.horizontal = match value.as_str() {
            "left" => Some("left"),
            // Justified text keeps its own placement: Excel stretches every
            // line but the last to the cell's width, which is not "left".
            "justify" => Some("justify"),
            // Distributed does the same to every line, last one included.
            "distributed" => Some("distributed"),
            "center" => Some("center"),
            // Center Across Selection is not "centred inside the cell": Excel
            // centres the text across the run of neighbours carrying the same
            // alignment and drops the borders between them, so a button drawn
            // as four cells reads as one box. The grid needs it kept apart.
            "centerContinuous" => Some("centerContinuous"),
            "right" => Some("right"),
            // "general" and "fill" fall through to the grid's own default.
            _ => None,
        };
    }
    if let Some(value) = attr(element, b"vertical") {
        slot.vertical = match value.as_str() {
            "top" => Some("top"),
            "center" | "justify" | "distributed" => Some("middle"),
            "bottom" => Some("bottom"),
            _ => None,
        };
    }
    if let Some(value) = attr(element, b"wrapText") {
        slot.wrap = value == "1" || value == "true";
    }
    if let Some(value) = attr(element, b"shrinkToFit") {
        slot.shrink = value == "1" || value == "true";
    }
    if let Some(value) = attr(element, b"textRotation").and_then(|v| v.parse::<i16>().ok()) {
        match value {
            // 255 is the stacked form, not an angle.
            255 => slot.stacked = true,
            // 91–180 is the clockwise half, written as the dial's -1…-90.
            91..=180 => slot.rotation = 90 - value,
            0..=90 => slot.rotation = value,
            _ => {}
        }
    }
    if let Some(value) = attr(element, b"readingOrder") {
        slot.reading_order = value.trim().parse::<u8>().unwrap_or(0).min(2);
    }
    if let Some(value) = attr(element, b"indent") {
        slot.indent = value.trim().parse::<u8>().unwrap_or(0);
    }
    if let Some(value) = attr(element, b"justifyLastLine") {
        slot.justify_last_line = Some(value != "0" && value != "false");
    }
}
