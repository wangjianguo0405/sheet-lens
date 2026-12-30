use super::*;
use crate::drawing::Anchor;
use std::path::Path;

#[test]
fn indexed_palette_overrides_the_stock_table() {
    // A 55-entry list fills indexes 8..63, leaving 63 to the stock table.
    let mut colors = String::new();
    for i in 0..55 {
        if i == 0 {
            colors.push_str("<rgbColor rgb=\"00ABCDEF\"/>");
        } else {
            colors.push_str(&format!("<rgbColor rgb=\"00{:06X}\"/>", i));
        }
    }
    let xml = format!("<styleSheet><colors><indexedColors>{colors}</indexedColors></colors></styleSheet>");
    let indexed = indexed_palette(&xml);
    assert_eq!(indexed[8].as_deref(), Some("#ABCDEF"));
    assert_eq!(indexed[9].as_deref(), Some("#000001"));
    assert_eq!(indexed[63].as_deref(), Some("#333333"));

    let palette = Palette {
        theme: &[],
        indexed: &indexed,
    };
    let mut color = BytesStart::new("color");
    color.push_attribute(("indexed", "8"));
    assert_eq!(color_of(&color, palette).as_deref(), Some("#ABCDEF"));
}

#[test]
fn reading_order_survives_the_alignment_walk() {
    let xml = r#"<styleSheet><cellXfs count="2">
            <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment readingOrder="2"/></xf>
            <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
        </cellXfs></styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);
    let rtl = styles.cell_style(0, 11.0).expect("rtl style");
    assert_eq!(rtl.reading_order, Some(2));
    assert!(styles.cell_style(1, 11.0).is_none());
}

fn sample_path() -> &'static str {
    concat!(env!("CARGO_MANIFEST_DIR"), "/../samples/sample-design.xlsx")
}

fn sample(sheet: &str) -> Option<SheetLayout> {
    if !Path::new(sample_path()).exists() {
        eprintln!("skipping: {} not found", sample_path());
        return None;
    }
    Some(read_cached(&mut Cache::default(), sample_path(), sheet).expect("layout should parse"))
}

/// The print DPI comes from the DEVMODE Excel stores beside the sheet: a
/// positive `dmPrintQuality`, or `dmYResolution` when that field holds a
/// `DMRES_*` code instead.
#[test]
fn printer_dpi_comes_from_the_stored_devmode() {
    let mut devmode = vec![0u8; 220];
    devmode[90..92].copy_from_slice(&600i16.to_le_bytes());
    assert_eq!(devmode_dpi(&devmode), Some(600));

    devmode[90..92].copy_from_slice(&(-1i16).to_le_bytes());
    devmode[96..98].copy_from_slice(&1200i16.to_le_bytes());
    assert_eq!(devmode_dpi(&devmode), Some(1200));

    devmode[96..98].copy_from_slice(&0i16.to_le_bytes());
    assert_eq!(devmode_dpi(&devmode), None);
}

/// The style stored for one cell, or `None` when it carries none.
fn style_at(layout: &SheetLayout, row: u32, col: u32) -> Option<&CellStyle> {
    layout.styles.get(style_index(layout, row, col)? as usize)
}

/// The built-in short date is drawn in the reader's pattern, not in a code
/// the file carries — so a Japanese machine gets `2026/10/26` out of the
/// same cell an American one draws `10/26/2026`.
#[test]
fn the_builtin_short_date_follows_the_reader() {
    // Set once for the whole process; no other test asks about these ids.
    set_short_date("yyyy/m/d".to_owned());
    assert_eq!(builtin_date_format(14).as_deref(), Some("yyyy/m/d"));
    assert_eq!(builtin_date_format(22).as_deref(), Some("yyyy/m/d h:mm"));
    // A format the workbook wrote itself is drawn as written.
    assert_eq!(builtin_date_format(15).as_deref(), Some("d-mmm-yy"));
}

/// The locale-dependent Japanese ids carry no code in the file; these
/// readings are what Excel's own NumberFormat gave for the same cells.
#[test]
fn the_builtin_japanese_dates_keep_their_excel_codes() {
    assert_eq!(builtin_date_format(31).as_deref(), Some("yyyy\"年\"m\"月\"d\"日\""));
    assert_eq!(builtin_date_format(32).as_deref(), Some("h\"時\"mm\"分\""));
    assert_eq!(builtin_date_format(33).as_deref(), Some("h\"時\"mm\"分\"ss\"秒\""));
    assert_eq!(builtin_date_format(55).as_deref(), Some("yyyy\"年\"m\"月\""));
    assert_eq!(builtin_date_format(56).as_deref(), Some("m\"月\"d\"日\""));
    assert_eq!(builtin_date_format(57).as_deref(), Some("[$-411]ge.m.d"));
    assert_eq!(
        builtin_date_format(58).as_deref(),
        Some("[$-411]ggge\"年\"m\"月\"d\"日\"")
    );
}

/// Each language's column of the standard's table, chosen by the reader.
#[test]
fn the_locale_tables_read_their_own_language() {
    assert_eq!(reader_locale_from_tag("ja-JP"), ReaderLocale::Japanese);
    assert_eq!(reader_locale_from_tag("zh-CN"), ReaderLocale::SimplifiedChinese);
    assert_eq!(reader_locale_from_tag("zh-Hant-TW"), ReaderLocale::TraditionalChinese);
    assert_eq!(reader_locale_from_tag("zh-HK"), ReaderLocale::TraditionalChinese);
    assert_eq!(reader_locale_from_tag("ko-KR"), ReaderLocale::Korean);
    // No column for English in the standard; the Japanese readings stay.
    assert_eq!(reader_locale_from_tag("en-US"), ReaderLocale::English);
    assert_eq!(
        builtin_date_format_for(ReaderLocale::English, 56).as_deref(),
        Some("m\"月\"d\"日\"")
    );

    // Id 56 is a date in the Japanese table and a time in the mainland one.
    assert_eq!(
        builtin_date_format_for(ReaderLocale::Japanese, 56).as_deref(),
        Some("m\"月\"d\"日\"")
    );
    assert_eq!(
        builtin_date_format_for(ReaderLocale::SimplifiedChinese, 56).as_deref(),
        Some("上午/下午h\"时\"mm\"分\"ss\"秒\"")
    );
    assert_eq!(
        builtin_date_format_for(ReaderLocale::SimplifiedChinese, 31).as_deref(),
        Some("yyyy\"年\"m\"月\"d\"日\"")
    );
    assert_eq!(
        builtin_date_format_for(ReaderLocale::TraditionalChinese, 27).as_deref(),
        Some("[$-404]e/m/d")
    );
    assert_eq!(
        builtin_date_format_for(ReaderLocale::Korean, 31).as_deref(),
        Some("yyyy\"년\" mm\"월\" dd\"일\"")
    );
}

#[test]
fn the_builtin_number_formats_keep_their_excel_codes() {
    assert_eq!(builtin_number_format(2).as_deref(), Some("0.00"));
    assert_eq!(builtin_number_format(4).as_deref(), Some("#,##0.00"));
    assert_eq!(builtin_number_format(9).as_deref(), Some("0%"));
    assert_eq!(builtin_number_format(39).as_deref(), Some("#,##0.00;(#,##0.00)"));
    assert_eq!(builtin_number_format(11).as_deref(), Some("0.00E+00"));
    assert_eq!(builtin_number_format(12).as_deref(), Some("# ?/?"));
    assert_eq!(builtin_number_format(48).as_deref(), Some("##0.0E+0"));
    // Currency ids are left to the plain rendering.
    assert_eq!(builtin_number_format(5), None);
}

fn style_index(layout: &SheetLayout, row: u32, col: u32) -> Option<u32> {
    layout
        .cell_runs
        .get(&row)?
        .iter()
        .find(|run| col >= run[0] && col <= run[1])
        .map(|run| run[2])
}

#[test]
fn converts_excel_units_to_pixels() {
    // Only the shape pass converts here now; the grid does it from the
    // font it measured. 8.43 is the familiar 64px stock column on Calibri.
    assert_eq!(chars_to_px(8.43), 64.0);
    assert_eq!(chars_to_px(8.0), 61.0);
    assert_eq!(chars_to_px(44.0), 313.0);
    assert_eq!(points_to_px(15.0), 20.0);
    assert_eq!(points_to_px(30.0), 40.0);
}

#[test]
fn reads_explicit_column_widths_and_row_heights() {
    let Some(layout) = sample("Logic") else { return };
    // Column widths stay in the file's own unit — eight characters wide,
    // not the 61px that unit happens to be on Calibri.
    assert_eq!(layout.col_widths_chars.get(&0), Some(&8.0));
    assert_eq!(layout.col_widths_chars.get(&1), Some(&14.0));
    assert_eq!(layout.col_widths_chars.get(&2), Some(&44.0));
    // Header row was given a 30pt height.
    assert_eq!(layout.row_heights_px.get(&0), Some(&40.0));
    // A row nobody touched gets no entry at all.
    assert_eq!(layout.row_heights_px.get(&5), None);
}

#[test]
fn undeclared_widths_fall_back_to_the_sheets_own_base_width() {
    let Some(layout) = sample("Logic") else { return };
    // The sheet writes baseColWidth="8" and never defaultColWidth, so
    // undeclared columns must be eight characters — matching Excel, not
    // something wider.
    assert_eq!(layout.default_col_width_chars, 8.43);
    // Excel saved this sheet with its own 13.5pt default row height.
    assert_eq!(layout.default_row_height_px, 18.0);
}

#[test]
fn stock_width_ranges_are_not_expanded_column_by_column() {
    let Some(layout) = sample("Summary") else { return };
    // Three explicit columns, not sixteen thousand.
    assert_eq!(layout.col_widths_chars.len(), 3);
    assert_eq!(layout.col_widths_chars.get(&0), Some(&16.0));
    assert_eq!(layout.col_widths_chars.get(&1), Some(&46.0));
    assert_eq!(layout.col_widths_chars.get(&2), Some(&20.0));
}

#[test]
fn reads_merged_regions() {
    let Some(layout) = sample("Summary") else { return };
    assert_eq!(layout.merges.len(), 1);
    let merge = &layout.merges[0];
    assert_eq!((merge.row, merge.col, merge.rows, merge.cols), (0, 0, 1, 2));
}

#[test]
fn reads_the_autofilter_range_and_applied_values() {
    let Some(layout) = sample("Query") else { return };
    let filter = layout.auto_filter.expect("autofilter should be present");
    assert_eq!((filter.row, filter.col, filter.rows, filter.cols), (0, 0, 401, 5));
    // colId is relative to the filter range and must be rebased.
    assert_eq!(
        filter.applied.get(&4).map(Vec::as_slice),
        Some(&["要確認".to_owned()][..])
    );
    assert!(filter.custom.contains(&0), "the custom filter should be read");

    // The filtered column is an outline group of its own, and the collapsed
    // B:C group beside it stays hidden while the filter is active.
    assert_eq!(layout.hidden_cols, vec![1, 2]);
    let outline = layout.outline.as_ref().expect("the sheet should have column groups");
    assert!(
        outline
            .cols
            .iter()
            .any(|col| col.from == 1 && col.to == 1 && col.level == 1)
    );
    assert!(
        outline
            .cols
            .iter()
            .any(|col| col.from == 2 && col.to == 2 && col.level == 1)
    );
    assert!(outline.cols.iter().any(|col| col.from == 3 && col.collapsed));
    assert!(
        outline
            .cols
            .iter()
            .any(|col| col.from == 4 && col.to == 4 && col.level == 1)
    );
}

#[test]
fn reads_cell_alignment_and_border_together() {
    let Some(layout) = sample("Summary") else { return };
    let title = style_at(&layout, 0, 0).expect("title should be styled");
    assert_eq!(title.horizontal, Some("center"));
    assert_eq!(title.vertical, Some("middle"));

    let border = title.border.as_ref().expect("title should be bordered");
    for edge in [&border.top, &border.right, &border.bottom, &border.left] {
        let edge = edge.as_ref().expect("every side should be set");
        assert_eq!(edge.line, "solid");
        assert_eq!(edge.width, 1);
        assert_eq!(edge.rank, 4);
        assert_eq!(edge.color.as_deref(), Some("#000000"));
    }

    // A cell with no style at all is simply absent.
    assert!(style_at(&layout, 1, 0).is_none());
}

/// `indent` is what holds a right-aligned number the right distance off the
/// border. The real screen definitions use it on dozens of styles, and
/// skipping it left every one of them a whole unit too far right.
#[test]
fn reads_the_indent_level_of_an_alignment() {
    let mut reader =
        XmlReader::from_str(r#"<alignment horizontal="right" vertical="center" indent="1" shrinkToFit="1"/>"#);
    let mut buf = Vec::new();
    let mut align = Align::default();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                read_alignment(&element, &mut align);
                break;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    assert_eq!(align.horizontal, Some("right"));
    assert_eq!(align.vertical, Some("middle"));
    assert_eq!(align.indent, 1);
    assert!(align.shrink);
}

/// `textRotation` carries two directions in one attribute: 0–90 turn one
/// way, and 91–180 are the angles the dialog calls −1 to −90, written as
/// 90 + degrees. 255 is not an angle at all — it stacks the characters one
/// under the next. Seventeen of the corpus's files use one of the three.
#[test]
fn reads_the_angles_text_rotation_stores() {
    let read = |xml: &str| -> Align {
        let mut reader = XmlReader::from_str(xml);
        let mut buf = Vec::new();
        let mut align = Align::default();
        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                    read_alignment(&element, &mut align);
                    break;
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
        align
    };

    assert_eq!(read(r#"<alignment textRotation="90"/>"#).rotation, 90);
    assert_eq!(read(r#"<alignment textRotation="45"/>"#).rotation, 45);
    // The dialog's -90, which is what a column heading read downwards is.
    assert_eq!(read(r#"<alignment textRotation="180"/>"#).rotation, -90);
    assert_eq!(read(r#"<alignment textRotation="135"/>"#).rotation, -45);

    // 255 is the stacked form rather than an angle, and the cell that says
    // nothing keeps both off.
    let stacked = read(r#"<alignment textRotation="255"/>"#);
    assert!(stacked.stacked);
    assert_eq!(stacked.rotation, 0);
    assert_eq!(read(r#"<alignment wrapText="1"/>"#).rotation, 0);
}

/// Center Across Selection has to reach the grid as itself. Collapsing it
/// into `center` centred each button label inside its own cell — a 14pt
/// sliver — instead of across the box the run of formatted cells draws.
#[test]
fn keeps_center_across_selection_apart_from_center() {
    for (attribute, expected) in [
        (r#"horizontal="centerContinuous""#, "centerContinuous"),
        (r#"horizontal="center""#, "center"),
    ] {
        let xml = format!(r#"<alignment {attribute}/>"#);
        let mut reader = XmlReader::from_str(&xml);
        let mut buf = Vec::new();
        let mut align = Align::default();
        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                    read_alignment(&element, &mut align);
                    break;
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
        assert_eq!(align.horizontal, Some(expected));
    }
}

#[test]
fn reads_the_workbooks_default_font() {
    let Some(layout) = sample("Summary") else { return };
    // The default font is whatever the workbook names; Excel rewrites it to
    // the machine's own when it saves, so only its presence and size are
    // stable. 11pt is 14.67px — not 15.
    assert!(layout.font_family.is_some());
    assert_eq!(layout.font_size_px, 14.67);
}

#[test]
fn points_to_font_px_keeps_the_fraction() {
    assert_eq!(points_to_font_px(11.0), 14.67);
    assert_eq!(points_to_font_px(9.0), 12.0);
    // Row heights still snap to whole pixels.
    assert_eq!(points_to_px(11.0), 15.0);
}

#[test]
fn the_extent_covers_cells_that_only_carry_a_style() {
    let Some(layout) = sample("History") else { return };
    // Column D holds a border and no values anywhere. calamine's range stops
    // at column C, so relying on it dropped the column — and with it the
    // line closing off the table's right edge.
    assert_eq!(layout.cols, 4);
}

#[test]
fn the_layout_extent_covers_the_sheets_rows_and_named_columns() {
    let Some(layout) = sample("Summary") else { return };
    // The pattern block reaches row 25, and the A1:B1 merge plus the styled
    // swatch column name three columns.
    assert_eq!((layout.rows, layout.cols), (25, 3));
}

#[test]
fn reads_a_note_and_where_it_sits() {
    let xml = r#"<xml xmlns:v="v" xmlns:x="x">
            <v:shape id="_x0000_s1025"><v:textbox><div>hello</div></v:textbox>
              <x:ClientData ObjectType="Note"><x:Anchor>1, 2, 3, 4, 5, 6, 7, 8</x:Anchor>
                <x:Row>4</x:Row><x:Column>7</x:Column></x:ClientData></v:shape>
            <v:shape id="_x0000_s1026"><x:ClientData ObjectType="Button">
                <x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>
        </xml>"#;
    let notes = parse_notes(xml);
    assert_eq!(notes.len(), 1, "a form control is not a note");
    assert_eq!((notes[0].row, notes[0].col), (4, 7));
    // The anchor's numbers pass through as the file wrote them.
    assert_eq!(notes[0].anchor, [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0]);
}

#[test]
fn reads_note_text_by_cell() {
    let xml = r#"<comments><authors><author>me</author></authors><commentList>
            <comment ref="B3" authorId="0"><text>
              <r><rPr><b/><sz val="9"/></rPr><t>hello</t></r><r><t xml:space="preserve"> world</t></r>
            </text></comment>
        </commentList></comments>"#;
    let map = parse_comments(xml);
    assert_eq!(map.len(), 1);
    let (text, font) = map.get(&(2, 1)).expect("B3 has a note");
    assert_eq!(text, "hello world");
    let font = font.as_ref().expect("the first run names a font");
    assert_eq!(font.size_px, Some(12.0), "9pt is 12px");
    assert!(font.bold);
}

#[test]
fn reads_a_hatch_fill() {
    let xml = r#"<styleSheet>
            <fills count="5">
                <fill><patternFill patternType="none"/></fill>
                <fill><patternFill patternType="gray125"/></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FF000000"/></patternFill></fill>
                <fill><patternFill patternType="lightUp"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFF00"/></patternFill></fill>
                <fill><patternFill patternType="lightDown"><fgColor rgb="FF0000FF"/><bgColor rgb="FFFFFFFF"/></patternFill></fill>
            </fills>
            <cellXfs count="5"><xf fillId="0"/><xf fillId="1"/><xf fillId="2"/><xf fillId="3"/><xf fillId="4"/></cellXfs>
        </styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);
    assert!(styles.cell_style(0, 14.67).is_none());

    // A pattern with no colours is Excel's automatic pair: black on white.
    let gray = styles.cell_style(1, 14.67).unwrap().pattern.unwrap();
    assert_eq!(gray.kind, "gray125");
    assert_eq!(gray.fg, "#000000");
    assert_eq!(gray.bg, "#FFFFFF");

    // A solid fill is still a colour and never a pattern.
    let solid = styles.cell_style(2, 14.67).unwrap();
    assert_eq!(solid.fill.as_deref(), Some("#FFFF00"));
    assert!(solid.pattern.is_none());

    let up = styles.cell_style(3, 14.67).unwrap().pattern.unwrap();
    assert_eq!(
        (up.kind, up.fg.as_str(), up.bg.as_str()),
        ("lightUp", "#FF0000", "#FFFF00")
    );
    let down = styles.cell_style(4, 14.67).unwrap().pattern.unwrap();
    assert_eq!(down.kind, "lightDown");
}

#[test]
fn reads_a_diagonal_border() {
    let xml = r#"<styleSheet><borders count="3">
            <border><left/><right/><top/><bottom/><diagonal/></border>
            <border diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="thick"><color rgb="FF0000FF"/></diagonal></border>
            <border diagonalUp="1" diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="dashed"><color rgb="FFFF0000"/></diagonal></border>
        </borders><cellXfs count="3"><xf borderId="0"/><xf borderId="1"/><xf borderId="2"/></cellXfs></styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);

    // The stock placeholder every border carries is not a rule.
    assert!(styles.cell_style(0, 14.67).is_none());

    let down = styles.cell_style(1, 14.67).unwrap().border.unwrap();
    assert!(down.diagonal_down);
    assert!(!down.diagonal_up);
    let edge = down.diagonal.expect("the diagonal style is kept");
    assert_eq!(edge.line, "solid");
    assert_eq!(edge.width, 3);
    assert_eq!(edge.color.as_deref(), Some("#0000FF"));

    let both = styles.cell_style(2, 14.67).unwrap().border.unwrap();
    assert!(both.diagonal_up && both.diagonal_down);
    assert_eq!(both.diagonal.unwrap().line, "dashed");
}

#[test]
fn reads_superscript_and_subscript_fonts() {
    let xml = r#"<styleSheet>
            <fonts count="3">
                <font><sz val="11"/><name val="MS Gothic"/></font>
                <font><vertAlign val="superscript"/><sz val="11"/><name val="MS Gothic"/></font>
                <font><vertAlign val="subscript"/><sz val="11"/><name val="MS Gothic"/></font>
            </fonts>
            <cellXfs count="3"><xf fontId="0"/><xf fontId="1"/><xf fontId="2"/></cellXfs>
        </styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);
    assert!(styles.cell_style(0, 14.67).is_none());
    assert_eq!(styles.cell_style(1, 14.67).unwrap().vert_align, Some("superscript"));
    assert_eq!(styles.cell_style(2, 14.67).unwrap().vert_align, Some("subscript"));

    // A run says the same thing in its own `<rPr>`.
    let xml =
        r#"<sst><si><r><t>X</t></r><r><rPr><vertAlign val="superscript"/><sz val="11"/></rPr><t>2</t></r></si></sst>"#;
    let runs = rich_strings(xml, Palette::EMPTY);
    let run = &runs[0].as_ref().unwrap()[1];
    assert_eq!(run.font.as_ref().unwrap().vert_align, Some("superscript"));
}

#[test]
fn a_rows_style_counts_only_with_custom_format() {
    let xml = r#"<styleSheet>
            <fonts count="1"><font><sz val="11"/></font></fonts>
            <fills count="2">
                <fill><patternFill patternType="none"/></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>
            </fills>
            <cellXfs count="2"><xf fontId="0" fillId="0"/><xf fontId="0" fillId="1"/></cellXfs>
        </styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);
    let sheet = br#"<worksheet><sheetData>
            <row r="1" s="1"/>
            <row r="2" s="1" customFormat="1"/>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&sheet[..], &styles, &[]).expect("layout");
    // Row 1 names a style but `customFormat` is off, so Excel applies none.
    assert_eq!(layout.row_styles.get(&0), None);
    let style = layout.row_styles.get(&1).expect("row 2 is styled");
    assert_eq!(layout.styles[*style as usize].fill.as_deref(), Some("#FFFF00"));
}

/// A generated sheet writes its formulas with an empty `<v/>` and lets
/// Excel work them out at open, so the formula is the only thing there is
/// to draw. A cached value does not make the formula go away: a workbook
/// that recalculates on load has values that are known to be stale.
#[test]
fn keeps_formulas_beside_the_values_the_file_cached() {
    let styles = parse_styles("<styleSheet/>", Palette::EMPTY);
    let sheet = br#"<worksheet><sheetData>
            <row r="10">
                <c r="B10"><f>ROW()-3</f><v/></c>
                <c r="C10" t="str"><f>ROW()</f><v>10</v></c>
                <c r="D10"><f t="shared" si="0" ref="D10:D12"/><v/></c>
                <c r="E10" t="inlineStr"><is><t>x</t></is></c>
            </row>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&sheet[..], &styles, &[]).expect("layout");
    assert_eq!(layout.formulas.get(&(9, 1)).map(String::as_str), Some("ROW()-3"));
    assert_eq!(
        layout.formulas.get(&(9, 2)).map(String::as_str),
        Some("ROW()"),
        "a cached value does not remove the formula"
    );
    assert_eq!(
        layout.formulas.get(&(9, 3)),
        None,
        "a shared formula with no text states nothing"
    );
    assert_eq!(layout.formulas.get(&(9, 4)), None, "an inline string is a value");
}

/// A shared formula is written once, on the first cell of its run, and the
/// other cells name it by `si`. A workbook that left their values out has
/// nothing to draw unless the formula moves to each cell's own place the
/// way Excel filled the run in.
#[test]
fn moves_a_shared_formula_to_every_cell_that_names_it() {
    let styles = parse_styles("<styleSheet/>", Palette::EMPTY);
    let sheet = br#"<worksheet><sheetData>
            <row r="10">
                <c r="B10"><f t="shared" ref="B10:D12" si="0">A10+$A$10+$A10+A$10+'My Sheet'!A10+LOG10(A10)+"A10"</f><v/></c>
                <c r="C10"><f t="shared" si="0"/><v/></c>
            </row>
            <row r="11"><c r="B11"><f t="shared" si="0"/><v/></c></row>
            <row r="12"><c r="B12"><f t="shared" si="0"/><v>7</v></c></row>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&sheet[..], &styles, &[]).expect("layout");
    let master = "A10+$A$10+$A10+A$10+'My Sheet'!A10+LOG10(A10)+\"A10\"";
    assert_eq!(layout.formulas.get(&(9, 1)).map(String::as_str), Some(master));
    assert_eq!(
        layout.formulas.get(&(9, 2)).map(String::as_str),
        Some("B10+$A$10+$A10+B$10+'My Sheet'!B10+LOG10(B10)+\"A10\""),
        "a column to the right moves the columns that are not pinned"
    );
    assert_eq!(
        layout.formulas.get(&(10, 1)).map(String::as_str),
        Some("A11+$A$10+$A11+A$10+'My Sheet'!A11+LOG10(A11)+\"A10\""),
        "a row below moves the rows that are not pinned"
    );
    assert_eq!(
        layout.formulas.get(&(11, 1)).map(String::as_str),
        Some("A12+$A$10+$A12+A$10+'My Sheet'!A12+LOG10(A12)+\"A10\""),
        "a cell with a cached value still gets the formula"
    );
}

#[test]
fn reads_whether_the_workbook_recalculates_on_load() {
    assert!(full_calc_on_load(
        r#"<workbook><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>"#
    ));
    assert!(!full_calc_on_load(r#"<workbook><calcPr calcId="191029"/></workbook>"#));
    assert!(!full_calc_on_load("<workbook/>"));
}

/// The entities inside a formula arrive as events of their own, and a
/// formula that loses one is a formula nothing can parse — `&` is how a
/// generated sheet builds an address out of a cell.
#[test]
fn keeps_the_entities_inside_a_formula() {
    let styles = parse_styles("<styleSheet/>", Palette::EMPTY);
    let sheet = br#"<worksheet><sheetData>
            <row r="10">
                <c r="B10"><f>INDIRECT("'"&amp;J10&amp;"'!U4")</f><v/></c>
                <c r="C10"><f>IF(A1&lt;&gt;B1,"&lt;","&gt;")</f><v/></c>
            </row>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&sheet[..], &styles, &[]).expect("layout");
    assert_eq!(
        layout.formulas.get(&(9, 1)).map(String::as_str),
        Some(r#"INDIRECT("'"&J10&"'!U4")"#)
    );
    assert_eq!(
        layout.formulas.get(&(9, 2)).map(String::as_str),
        Some(r#"IF(A1<>B1,"<",">")"#)
    );
}

/// Excel writes an autofilter over its header row and opens it over the
/// rows that continue the table. A WBS stored `O4:ET4` for a table ending
/// at row 82; read as one row, the drop-down counted nothing and the
/// filter hid nothing.
#[test]
fn a_header_only_autofilter_reaches_the_table_below_it() {
    let cache = Cache::default();
    let xml = br#"<worksheet><autoFilter ref="A1:C1"/><sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>
            <row r="2"><c r="A2"><v>1</v></c></row>
            <row r="3"><c r="B3"><v>2</v></c></row>
            <row r="4"><c r="C4" s="0"/></row>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    // Row 4 is styled but holds no value, and a fill alone does not carry
    // the range past it. The used range still reaches the row Excel shades.
    assert_eq!(layout.auto_filter.expect("filter").rows, 3);
    assert_eq!(layout.rows, 4);
}

#[test]
fn an_autofilter_does_not_reach_across_a_blank_row() {
    let cache = Cache::default();
    let xml = br#"<worksheet><autoFilter ref="A1:C1"/><sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>
            <row r="2"><c r="A2"><v>1</v></c></row>
            <row r="5"><c r="E5" t="inlineStr"><is><t>note</t></is></c></row>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    // A value beside the blank row, outside the filter's columns, does not
    // keep the walk going.
    assert_eq!(layout.auto_filter.expect("filter").rows, 2);
}

#[test]
fn a_stored_autofilter_range_reaches_past_a_blank_row_inside_it() {
    let cache = Cache::default();
    let xml = br#"<worksheet><autoFilter ref="A1:C2"/><sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>H</t></is></c></row>
            <row r="2"><c r="A2"><v>1</v></c></row>
            <row r="6"><c r="A6"><v>2</v></c></row>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    // The range ends at row 2 and the walk starts there; rows 3 to 5 are
    // blank, so it stops at the reference's own end rather than reaching
    // row 6. Excel only continues while the rows run on without a gap.
    assert_eq!(layout.auto_filter.expect("filter").rows, 2);
}

#[test]
fn reads_the_columns_a_custom_filter_hides() {
    let cache = Cache::default();
    let xml = br#"<worksheet><autoFilter ref="A1:C5"><filterColumn colId="2"><customFilters and="1"><customFilter operator="greaterThan" val="20"/></customFilters></filterColumn></autoFilter><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    let filter = layout.auto_filter.expect("autofilter should be present");
    // `colId` is relative to the range, so it is rebased like the values.
    assert_eq!(filter.custom, vec![2]);
    // A condition is not a value list: nothing goes in `applied`.
    assert!(filter.applied.is_empty());
}

#[test]
fn reads_a_data_validation_rule() {
    let cache = Cache::default();
    // Excel's `showDropDown` is inverted: writing it hides the in-cell
    // dropdown, which is what `InCellDropdown = False` produces.
    let xml = br#"<worksheet><dataValidations><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" showDropDown="1" promptTitle="Pick" prompt="Choose" sqref="B1 C3:D4"><formula1>"a,b"</formula1></dataValidation></dataValidations><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert_eq!(layout.validations.len(), 1);
    let rule = &layout.validations[0];
    assert_eq!(rule.kind, "list");
    assert_eq!(rule.formula1.as_deref(), Some("\"a,b\""));
    assert!(rule.allow_blank);
    assert!(rule.hide_dropdown);
    assert!(rule.show_input);
    assert_eq!(rule.prompt_title.as_deref(), Some("Pick"));
    assert_eq!(rule.prompt.as_deref(), Some("Choose"));
    assert_eq!(rule.ranges.len(), 2);
    let block = &rule.ranges[1];
    assert_eq!((block.row, block.col, block.rows, block.cols), (2, 2, 2, 2));
}

#[test]
fn reads_a_validation_list_escaped_as_entities() {
    let cache = Cache::default();
    // A file that escapes its characters delivers the list in pieces, with
    // an entity event between them. Keeping only the last text fragment
    // left a lone quote, and the in-cell dropdown then offered nothing.
    let xml = br#"<worksheet><dataValidations><dataValidation type="list" sqref="B1"><formula1>"&#23550;&#35937;,&#23550;&#35937;&#22806;"</formula1></dataValidation></dataValidations><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert_eq!(layout.validations[0].formula1.as_deref(), Some("\"対象,対象外\""));
}

#[test]
fn reads_the_rows_and_columns_a_sheet_view_freezes() {
    let cache = Cache::default();
    let xml = br#"<worksheet><sheetViews><sheetView><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert_eq!((layout.frozen_rows, layout.frozen_cols), (2, 1));

    // A writer that leaves the splits out still names the scrolling
    // region's first cell; the count is what that cell's position implies.
    let xml = br#"<worksheet><sheetViews><sheetView><pane topLeftCell="B3" state="frozen"/></sheetView></sheetViews><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert_eq!((layout.frozen_rows, layout.frozen_cols), (2, 1));

    // A split pane is not a frozen one: nothing is held still, and its
    // splits are positions in 1/20 pt rather than counts.
    let xml = br#"<worksheet><sheetViews><sheetView><pane xSplit="2310" ySplit="2070" topLeftCell="C1" state="split"/></sheetView></sheetViews><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert_eq!((layout.frozen_rows, layout.frozen_cols), (0, 0));
    let split = layout.split.expect("split pane");
    assert_eq!((split.x_twips, split.y_twips), (2310.0, 2070.0));
    assert_eq!(split.top_left, Some([0, 2]));
}

/// Custom sheet views each keep a pane of their own, and they are not where
/// the file opens: one workbook carried thirteen, and reading the last one
/// froze seven rows and scrolled the sheet to its corner.
#[test]
fn a_custom_sheet_views_pane_is_not_the_view_the_sheet_opens_at() {
    let cache = Cache::default();
    let xml = br#"<worksheet><sheetViews><sheetView><pane xSplit="14" ySplit="4" topLeftCell="O5" state="frozen"/>
                <autoFilter ref="O4:ET69"><filterColumn colId="1" showButton="0"/></autoFilter>
            </sheetView></sheetViews>
            <customSheetViews><customSheetView guid="{1}" showAutoFilter="1">
                <pane xSplit="14" ySplit="7" topLeftCell="BW45" state="frozen"/>
                <autoFilter ref="A7:EV119"><filterColumn colId="0" showButton="0"/></autoFilter>
            </customSheetView></customSheetViews><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert_eq!((layout.frozen_rows, layout.frozen_cols), (4, 14));
    assert_eq!(layout.view_top_left, Some([4, 14]));
    // Its filter columns are relative to its own range, not this one's.
    let filter = layout.auto_filter.expect("the sheet view's filter");
    assert_eq!(filter.hidden_buttons, vec![15]);
}

#[test]
fn reads_the_outline_levels_and_the_summary_side() {
    let cache = Cache::default();
    let xml = br#"<worksheet><sheetPr><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr><cols>
            <col min="2" max="4" hidden="1" outlineLevel="1" width="0" customWidth="1"/>
            <col min="5" max="5" collapsed="1" width="9"/>
        </cols><sheetData>
            <row r="3" hidden="1" outlineLevel="2"></row>
            <row r="4" collapsed="1"></row>
        </sheetData></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    let outline = layout.outline.expect("outline should be present");
    assert!(!outline.summary_below);
    assert!(!outline.summary_right);
    assert_eq!(outline.rows.len(), 2);
    assert_eq!((outline.rows[0].row, outline.rows[0].level), (2, 2));
    assert!(!outline.rows[0].collapsed);
    assert_eq!(outline.rows[1].row, 3);
    assert!(outline.rows[1].collapsed);
    assert_eq!(outline.cols.len(), 2);
    assert_eq!((outline.cols[0].from, outline.cols[0].to), (1, 3));
    assert_eq!(outline.cols[0].level, 1);
    assert!(outline.cols[1].collapsed);

    // A sheet that groups nothing writes no outline at all.
    let plain = br#"<worksheet><sheetData><row r="1"></row></sheetData></worksheet>"#;
    let layout = parse_sheet(&plain[..], &cache.styles, &[]).expect("layout");
    assert!(layout.outline.is_none());
}

#[test]
fn reads_the_gridline_visibility_setting() {
    let Some(shown) = sample("Summary") else { return };
    // No showGridLines attribute means Excel's default, which is on.
    assert!(shown.show_grid_lines);
    let history = sample("History").unwrap();
    assert!(!history.show_grid_lines);
    // The same sheet hides its row and column headings, and the summary
    // leaves that attribute out — Excel's default is to show them.
    assert!(!history.show_headings);
    assert!(shown.show_headings);
}

/// Headings hide the row numbers and column letters, and the attribute is
/// left out when they are on.
#[test]
fn reads_the_headings_visibility_setting() {
    let cache = Cache::default();
    let hidden = br#"<worksheet><sheetViews><sheetView showRowColHeaders="0"/></sheetViews><sheetData/></worksheet>"#;
    let layout = parse_sheet(&hidden[..], &cache.styles, &[]).expect("layout");
    assert!(!layout.show_headings);

    let shown = br#"<worksheet><sheetViews><sheetView/></sheetViews><sheetData/></worksheet>"#;
    let layout = parse_sheet(&shown[..], &cache.styles, &[]).expect("layout");
    assert!(layout.show_headings);
}

#[test]
fn reads_a_cells_own_font_size() {
    let Some(layout) = sample("Summary") else { return };
    let title = style_at(&layout, 0, 0).expect("title should be styled");
    assert!(title.bold);
    // 22pt is 29.33px, against a 14.67px default — rendering it at the
    // default size is what made headings look nothing like Excel.
    assert_eq!(title.size_px, Some(29.33));
    assert_eq!(title.color.as_deref(), Some("#1F3864"));
    // Body cells keep the default and store no size at all.
    assert!(style_at(&layout, 2, 0).is_none());
}

#[test]
fn reads_a_cells_background_fill() {
    let Some(layout) = sample("Summary") else { return };
    let title = style_at(&layout, 0, 0).expect("title should be styled");
    assert_eq!(title.fill.as_deref(), Some("#DEEBF7"));
    // A cell that declares no fill carries none.
    assert!(style_at(&layout, 2, 0).is_none());
}

#[test]
fn reads_cell_pattern_fills_from_the_sample() {
    let Some(layout) = sample("Summary") else { return };
    let first = style_at(&layout, 8, 1).expect("the first swatch should be styled");
    let pattern = first.pattern.as_ref().expect("the first swatch should be a pattern");
    assert_eq!(
        (pattern.kind, pattern.fg.as_str(), pattern.bg.as_str()),
        ("lightGray", "#000000", "#FFFFFF")
    );

    // The second swatch column is the same pattern in the other colour pair.
    let red = style_at(&layout, 8, 2)
        .and_then(|style| style.pattern.as_ref())
        .expect("the second swatch should be a pattern");
    assert_eq!((red.fg.as_str(), red.bg.as_str()), ("#FF0000", "#FFFF00"));

    let last = style_at(&layout, 24, 1)
        .and_then(|style| style.pattern.as_ref())
        .expect("the last swatch should be a pattern");
    assert_eq!(last.kind, "lightTrellis");
}

#[test]
fn reads_the_view_sheet() {
    let Some(layout) = sample("View") else { return };
    assert_eq!(layout.zoom_scale, Some(125));
    assert_eq!((layout.frozen_rows, layout.frozen_cols), (1, 1));
    assert_eq!(layout.view_top_left, Some([1, 1]));
    assert!(layout.hidden_rows.contains(&4), "row 5 should be hidden");

    let outline = layout.outline.as_ref().expect("the sheet should have an outline");
    assert!(!outline.summary_below);
    assert!(!outline.summary_right);
    assert!(outline.rows.iter().any(|row| row.row == 6 && row.level == 1));
    assert!(outline.rows.iter().any(|row| row.row == 9 && row.level == 2));
    assert!(
        outline
            .rows
            .iter()
            .any(|row| row.row == 11 && row.level == 1 && !row.collapsed)
    );
    assert!(outline.rows.iter().any(|row| row.row == 12 && row.collapsed));
    assert!(
        outline
            .cols
            .iter()
            .any(|col| col.from == 3 && col.to == 4 && col.level == 2 && col.collapsed)
    );
    assert!(
        outline
            .cols
            .iter()
            .any(|col| col.from == 5 && col.to == 5 && col.level == 1 && !col.collapsed)
    );
}

#[test]
fn reads_a_split_pane() {
    let Some(layout) = sample("Logic") else { return };
    let split = layout.split.as_ref().expect("Logic should carry a split");
    assert_eq!((split.x_twips, split.y_twips), (11760.0, 4380.0));
    assert_eq!(split.top_left, None);
    assert_eq!((layout.frozen_rows, layout.frozen_cols), (0, 0));

    let history = sample("History").expect("History should parse");
    assert!(history.split.is_none(), "History keeps the ordinary view");
}

#[test]
fn reads_the_print_sheet() {
    let Some(layout) = sample("Print") else { return };
    let area = layout.print_area.expect("the print area should be read");
    assert_eq!((area.row, area.col, area.rows, area.cols), (0, 0, 40, 12));
    assert!(
        layout
            .merges
            .iter()
            .any(|merge| (merge.row, merge.col, merge.rows, merge.cols) == (1, 0, 1, 2))
    );
    assert!(
        layout
            .merges
            .iter()
            .any(|merge| (merge.row, merge.col, merge.rows, merge.cols) == (19, 0, 1, 4))
    );

    let setup = &layout.page_setup;
    assert_eq!(setup.paper_size, 9);
    assert!(setup.landscape);
    // Excel dropped the fixed scale when it saved; the fit-to-page flag and
    // the page dimensions it kept still say how the sheet fits.
    assert_eq!(setup.scale, 100);
    assert!(setup.fit_to_page);
    assert_eq!((setup.fit_to_width, setup.fit_to_height), (1, 2));
    assert!(setup.page_order_over_then_down);
    assert_eq!(setup.row_breaks, [19]);
    assert_eq!(setup.col_breaks, [5]);

    let titles = setup.print_titles.as_ref().expect("the print titles should be read");
    assert_eq!(titles.rows, Some([0, 1]));
    assert_eq!(titles.cols, Some([0, 0]));

    let options = &setup.print_options;
    assert!(options.horizontal_centered);
    assert!(options.vertical_centered);
    assert!(options.headings);
    assert!(options.grid_lines);
}

#[test]
fn reads_the_themes_fill_styles() {
    let xml = r#"<a:theme xmlns:a="a"><a:themeElements><a:fmtScheme><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="81000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#;
    let fills = parse_theme_fills(xml);
    assert_eq!(fills.len(), 2);
    assert!(fills[0].stops.is_empty());
    let gradient = &fills[1];
    assert_eq!(gradient.angle, 90.0);
    assert_eq!(gradient.stops.len(), 2);
    assert_eq!(gradient.stops[0].pos, 0.0);
    assert_eq!(gradient.stops[1].pos, 1.0);
    let mods: Vec<(&str, f64)> = gradient.stops[0]
        .mods
        .iter()
        .map(|m| (m.name.as_str(), m.value))
        .collect();
    assert_eq!(mods, vec![("lumMod", 1.1), ("tint", 0.67)]);
}

/// `<hyperlinks>`: Excel writes an in-workbook jump as a relationship targeting
/// `#'Sheet'!A1` (marked External), other writers put the reference in
/// `location`; anything else is an outside address. `r:id` resolves through
/// the sheet's rels.
#[test]
fn reads_hyperlinks_of_both_forms() {
    use std::io::{Cursor, Write};
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    zip.start_file("xl/worksheets/_rels/sheet1.xml.rels", options).unwrap();
    zip.write_all(
        br##"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="#'It''s a sheet'!$B$3" TargetMode="External"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/></Relationships>"##,
    )
    .unwrap();
    let bytes = zip.finish().unwrap().into_inner();
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let xml = r#"<worksheet xmlns:r="r"><hyperlinks><hyperlink ref="A11" r:id="rId1"/><hyperlink ref="C2:D4" location="'Other'!A1"/><hyperlink ref="F1" r:id="rId2"/><hyperlink ref="G1" location="H5"/></hyperlinks></worksheet>"#;
    let links = read_hyperlinks(&mut archive, "xl/worksheets/sheet1.xml", xml);
    assert_eq!(links.len(), 4);
    assert_eq!(
        (links[0].row, links[0].col, links[0].rows, links[0].cols),
        (10, 0, 1, 1)
    );
    assert!(matches!(
        &links[0].target,
        crate::layout::HyperlinkTarget::Cell { sheet: Some(sheet), row: 2, col: 1 } if sheet == "It's a sheet"
    ));
    assert_eq!((links[1].row, links[1].col, links[1].rows, links[1].cols), (1, 2, 3, 2));
    assert!(matches!(
        &links[1].target,
        crate::layout::HyperlinkTarget::Cell { sheet: Some(sheet), row: 0, col: 0 } if sheet == "Other"
    ));
    assert!(matches!(
        &links[2].target,
        crate::layout::HyperlinkTarget::Url { url } if url == "https://example.com/?a=1&b=2"
    ));
    assert!(matches!(
        &links[3].target,
        crate::layout::HyperlinkTarget::Cell {
            sheet: None,
            row: 4,
            col: 7
        }
    ));
}

#[test]
fn reads_the_drawing_sheet() {
    let Some(layout) = sample("Drawing") else { return };
    assert_eq!(layout.drawings.len(), 72);

    let solid = layout
        .drawings
        .iter()
        .find(|shape| shape.kind == "rect" && shape.fill.as_ref().is_some_and(|fill| fill.color == "#FFC000"))
        .expect("the solid rectangle should be read");
    let text = solid
        .text
        .as_ref()
        .and_then(|text| text.paras.first())
        .and_then(|para| para.first());
    assert_eq!(text.map(|run| run.text.as_str()), Some("solid fill"));

    let linear = layout.drawings.iter().find(|shape| shape.kind == "roundRect").unwrap();
    let linear_fill = linear.fill.as_ref().unwrap();
    assert_eq!(linear_fill.stops.len(), 2);
    assert_eq!(linear_fill.angle, 90.0);
    assert!(linear_fill.radial.is_none());

    let radial = layout
        .drawings
        .iter()
        .find(|shape| shape.kind == "ellipse" && shape.fill.is_some());
    let radial_fill = radial.unwrap().fill.as_ref().unwrap();
    assert_eq!(
        radial_fill.radial.as_ref().map(|path| path.kind.as_str()),
        Some("circle")
    );

    let turned = layout.drawings.iter().find(|shape| shape.kind == "triangle").unwrap();
    assert_eq!(turned.rot, 30.0);
    assert!(turned.flip_h);

    let connector = layout.drawings.iter().find(|shape| shape.kind == "line").unwrap();
    let line = connector.line.as_ref().expect("the connector should carry its stroke");
    assert_eq!(line.dash.as_deref(), Some("sysDash"));
    assert!(line.head.is_some() && line.tail.is_some());

    // A connector run along one row has a zero-height box, which the renderer
    // must still draw rather than divide by.
    let flat = layout
        .drawings
        .iter()
        .find(|shape| {
            matches!(
                shape.anchor,
                Anchor::TwoCell {
                    from_row,
                    to_row,
                    from_col,
                    to_col,
                    ..
                } if shape.kind == "line" && from_row == to_row && from_col != to_col
            )
        })
        .expect("the flat connector should be read");
    assert!(matches!(flat.anchor, Anchor::TwoCell { from_col: 2, .. }));

    // A shape that names a style fill and no fill of its own takes the theme's
    // fill style: a three-stop gradient on the referenced accent.
    let styled = layout
        .drawings
        .iter()
        .find(|shape| shape.kind == "bevel")
        .expect("the bevel");
    let styled_fill = styled.fill.as_ref().expect("the style's gradient");
    assert_eq!(styled_fill.stops.len(), 3);
    assert_eq!(styled_fill.angle, 270.0);
    assert_eq!(styled_fill.color, styled_fill.stops[0].color);

    // Both ways a hyperlink is written: `location` on the element, and an
    // `r:id` whose relationship target is `#'Sheet'!A1`.
    assert_eq!(layout.hyperlinks.len(), 2);
    assert!(matches!(
        &layout.hyperlinks[0].target,
        crate::layout::HyperlinkTarget::Cell { sheet: Some(sheet), row: 0, col: 0 } if sheet == "Summary"
    ));
    assert!(matches!(
        &layout.hyperlinks[1].target,
        crate::layout::HyperlinkTarget::Cell { sheet: Some(sheet), row: 2, col: 2 } if sheet == "Styles"
    ));

    assert_eq!(layout.drawings.iter().filter(|shape| shape.group.is_some()).count(), 3);

    // A group on a oneCellAnchor carries the anchor's own box: Excel draws it
    // at that size, not at what the parser's approximate column widths add up to.
    let sized = layout
        .drawings
        .iter()
        .find(|shape| matches!(shape.anchor, Anchor::OneCell { .. }))
        .expect("the sized group should carry its anchor");
    assert_eq!(sized.kind, "picture");
    assert_eq!(
        sized.anchor,
        Anchor::OneCell {
            col: 12,
            x: 0.0,
            row: 14,
            y: 0.0,
            width: 120.0,
            height: 80.0,
        }
    );
    assert!(sized.group.is_some());

    // An absoluteAnchor comes through as the pixel position from the sheet's
    // origin and the pixel size it declares — nothing went back through a
    // column width.
    let absolute = layout
        .drawings
        .iter()
        .find(|shape| matches!(shape.anchor, Anchor::Absolute { .. }))
        .expect("the absolute anchor should be read");
    assert_eq!(
        absolute.anchor,
        Anchor::Absolute {
            x: 20.0,
            y: 30.0,
            width: 100.0,
            height: 50.0,
        }
    );
    assert!(absolute.group.is_none());

    let custom = layout.drawings.iter().find(|shape| shape.kind == "custom").unwrap();
    assert!(!custom.custom.as_ref().unwrap().paths.is_empty());

    let picture = layout.drawings.iter().find(|shape| shape.kind == "picture").unwrap();
    assert_eq!(picture.media.as_deref(), Some("xl/media/image1.png"));

    // A picture's type comes from its bytes, not its part name: the file also
    // stores one as `xl/media/image2.tmp`, which `read_media` sniffs.
    let typed = layout
        .drawings
        .iter()
        .find(|shape| shape.media.as_deref() == Some("xl/media/image2.tmp"))
        .expect("a picture stored under a non-image extension should still be read");
    assert_eq!(typed.kind, "picture");

    let cropped = layout
        .drawings
        .iter()
        .find(|shape| shape.crop.is_some())
        .expect("the cropped picture should carry its crop");
    assert_eq!(cropped.crop, Some([0.25, 0.25, 0.25, 0.25]));

    let adjusted = layout
        .drawings
        .iter()
        .find(|shape| !shape.adjust.is_empty())
        .expect("the adjusted roundRect should carry its adjustment");
    assert_eq!(adjusted.adjust, vec![16667.0]);

    let stacked = layout
        .drawings
        .iter()
        .find(|shape| shape.text.as_ref().and_then(|text| text.vert.as_deref()) == Some("wordArtVertRtl"))
        .expect("the stacked text box should carry its direction");
    assert_eq!(stacked.text.as_ref().unwrap().paras[0][0].text, "stacked");

    let spaced = layout
        .drawings
        .iter()
        .find(|shape| shape.text.as_ref().is_some_and(|text| !text.line_spacing.is_empty()))
        .expect("the spaced text box should carry its line spacing");
    assert_eq!(
        spaced.text.as_ref().unwrap().line_spacing,
        vec![
            Some(crate::drawing::LineSpacing::Percent { value: 1.5 }),
            Some(crate::drawing::LineSpacing::Percent { value: 1.5 }),
        ]
    );

    let patterns: Vec<&str> = layout
        .drawings
        .iter()
        .filter_map(|shape| shape.fill.as_ref()?.pattern.as_ref().map(|fill| fill.kind.as_str()))
        .collect();
    assert_eq!(patterns.len(), 54);
    for prst in ["pct5", "horz", "dnDiag", "zigZag"] {
        assert!(patterns.contains(&prst), "the {prst} pattern should be read");
    }

    let note = layout
        .notes
        .iter()
        .find(|note| (note.row, note.col) == (1, 1))
        .expect("the note should be read");
    assert_eq!(note.text, "sample note");
    assert!(note.font.as_ref().is_some_and(|font| font.bold));
}

#[test]
fn reads_a_merged_header_filter() {
    let Some(layout) = sample("MergedFilter") else { return };
    let filter = layout.auto_filter.as_ref().expect("the sheet should be filtered");
    assert_eq!((filter.row, filter.col, filter.rows, filter.cols), (0, 0, 21, 5));

    // The file puts no button on the columns the merged header covers and one
    // on the right edge; the filter itself is stored against the left column.
    assert!(filter.hidden_buttons.contains(&0));
    assert!(filter.hidden_buttons.contains(&1));
    assert!(!filter.hidden_buttons.contains(&2), "the right edge keeps its button");
    assert_eq!(
        filter.applied.get(&0).map(Vec::as_slice),
        Some(&["Alpha".to_owned()][..])
    );

    let header = layout
        .merges
        .iter()
        .find(|merge| (merge.row, merge.col, merge.rows, merge.cols) == (0, 0, 1, 3))
        .expect("the header should be merged across its columns");
    assert_eq!(
        header.col + header.cols,
        3,
        "the button column is the merge's right edge"
    );

    assert!(layout.hidden_rows.contains(&2), "the beta rows are filtered out");
}

#[test]
fn reads_the_combos_sheet() {
    let Some(layout) = sample("Combos") else { return };
    assert!(layout.hidden_rows.contains(&5));
    assert!(layout.hidden_cols.contains(&4));

    let junction = style_at(&layout, 3, 4).expect("the hidden-border grid should be styled");
    let border = junction.border.as_ref().expect("it should carry a border");
    assert_eq!(border.left.as_ref().unwrap().line, "solid");
    assert_eq!(border.top.as_ref().unwrap().line, "solid");

    assert!(
        layout
            .merges
            .iter()
            .any(|merge| (merge.row, merge.col, merge.rows, merge.cols) == (9, 0, 2, 3))
    );
    assert_eq!(style_at(&layout, 9, 0).unwrap().fill.as_deref(), Some("#00B0F0"));
    assert_eq!(style_at(&layout, 10, 2).unwrap().fill.as_deref(), Some("#FFFF00"));

    let up_left = style_at(&layout, 12, 0).unwrap().border.as_ref().unwrap();
    assert_eq!(up_left.left.as_ref().unwrap().color.as_deref(), Some("#FF0000"));
    assert_eq!(up_left.top.as_ref().unwrap().color.as_deref(), Some("#FF0000"));
    let down_right = style_at(&layout, 13, 2).unwrap().border.as_ref().unwrap();
    assert_eq!(down_right.right.as_ref().unwrap().color.as_deref(), Some("#FF0000"));
    assert_eq!(down_right.bottom.as_ref().unwrap().color.as_deref(), Some("#FF0000"));

    assert_eq!(style_at(&layout, 16, 9).unwrap().horizontal, Some("left"));
    assert_eq!(style_at(&layout, 17, 10).unwrap().horizontal, Some("center"));
    assert_eq!(style_at(&layout, 18, 11).unwrap().horizontal, Some("right"));

    let duplicates: Vec<_> = layout
        .rich_cells
        .iter()
        .filter(|cell| cell.col == 1 && (cell.row == 23 || cell.row == 24))
        .collect();
    assert_eq!(duplicates.len(), 2);
    let text_a: String = duplicates[0].runs.iter().map(|run| run.text.as_str()).collect();
    let text_b: String = duplicates[1].runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(text_a, text_b);
    assert_eq!(
        duplicates[0].runs[0].font.as_ref().and_then(|font| font.bold),
        Some(true)
    );
    assert_eq!(
        duplicates[1].runs[0].font.as_ref().and_then(|font| font.italic),
        Some(true)
    );

    // A hand-written `<scheme val="minor">` beside the name: Excel lets the
    // scheme win, this reader deliberately keeps the name (see the inventory's
    // theme-scheme measurement).
    assert_eq!(
        style_at(&layout, 26, 1).unwrap().family.as_deref(),
        Some("Times New Roman")
    );

    // The workbook overrides index 63 of the indexed palette.
    assert_eq!(style_at(&layout, 9, 6).unwrap().fill.as_deref(), Some("#7030A0"));
}

#[test]
fn reads_the_rules_sheet() {
    let Some(layout) = sample("Rules") else { return };
    assert_eq!(
        layout.names.get("ColorList").map(String::as_str),
        Some("Rules!$K$3:$K$5")
    );

    let kinds: Vec<&str> = layout.validations.iter().map(|rule| rule.kind.as_str()).collect();
    assert_eq!(
        kinds,
        [
            "list",
            "list",
            "whole",
            "decimal",
            "date",
            "time",
            "textLength",
            "custom",
            "list"
        ]
    );

    let inline = &layout.validations[0];
    assert_eq!(inline.formula1.as_deref(), Some("\"Red,Green,Blue\""));
    assert_eq!(inline.prompt_title.as_deref(), Some("Pick a colour"));
    assert_eq!(inline.prompt.as_deref(), Some("Choose one of the list."));
    assert_eq!(inline.error_title.as_deref(), Some("Not allowed"));
    assert_eq!(inline.error.as_deref(), Some("Pick from the list."));
    assert!(inline.allow_blank);

    let named = &layout.validations[1];
    assert_eq!(named.formula1.as_deref(), Some("ColorList"));
    assert!(!named.allow_blank);

    let whole = &layout.validations[2];
    assert_eq!(
        (whole.formula1.as_deref(), whole.formula2.as_deref()),
        (Some("1"), Some("10"))
    );

    assert!(layout.validations[8].hide_dropdown, "showDropDown is inverted");

    // The dxf rules are folded into the cells they fire on.
    assert_eq!(style_at(&layout, 3, 0).unwrap().fill.as_deref(), Some("#DDEBF7"));
    let cell_is = style_at(&layout, 8, 1).unwrap();
    assert!(cell_is.bold);
    assert_eq!(cell_is.color.as_deref(), Some("#FF0000"));
    assert_eq!(style_at(&layout, 3, 2).unwrap().fill.as_deref(), Some("#FFFF00"));
    assert_eq!(style_at(&layout, 3, 3).unwrap().fill.as_deref(), Some("#FFC000"));
    assert!(
        style_at(&layout, 3, 5).unwrap().fill.is_some(),
        "the colour scale should paint"
    );

    // Data bars and icons are paints of their own, not cell styles.
    assert_eq!(layout.data_bars.len(), 48);
    assert_eq!(layout.icons.len(), 12);

    // The x14 extension gives the two right-hand bars their axis and colour.
    let auto = layout
        .data_bars
        .iter()
        .find(|bar| bar.col == 15 && bar.row == 2)
        .expect("the automatic-axis bar");
    assert!((auto.axis.unwrap_or(0.0) - 0.454_545_454_5).abs() < 1e-9);
    assert_eq!(auto.axis_color.as_deref(), Some("#000000"));
    let middle = layout
        .data_bars
        .iter()
        .find(|bar| bar.col == 16 && bar.row == 2)
        .expect("the middle-axis bar");
    assert_eq!(middle.axis, Some(0.5));
    assert_eq!(layout.data_bars.iter().filter(|bar| bar.negative).count(), 10);

    // The rank, average and two-colour scale rules fold into the cells too.
    assert_eq!(style_at(&layout, 2, 12).unwrap().fill.as_deref(), Some("#FFE699"));
    assert_eq!(style_at(&layout, 2, 13).unwrap().fill.as_deref(), Some("#B7DEE8"));
    assert!(style_at(&layout, 2, 14).unwrap().fill.is_some());
}

#[test]
fn reads_the_style_extras() {
    let Some(layout) = sample("Styles") else { return };

    let italic_bold = style_at(&layout, 74, 1).unwrap();
    assert!(italic_bold.bold && italic_bold.italic);
    let single_acct = style_at(&layout, 75, 1).unwrap();
    assert_eq!(single_acct.underline, Some("single"));
    assert!(single_acct.underline_accounting);
    let double_acct = style_at(&layout, 76, 1).unwrap();
    assert_eq!(double_acct.underline, Some("double"));
    assert!(double_acct.underline_accounting);
    assert_eq!(style_at(&layout, 77, 1).unwrap().size_px, Some(12.0));
    assert_eq!(style_at(&layout, 78, 1).unwrap().size_px, Some(21.33));
    assert_eq!(style_at(&layout, 79, 1).unwrap().size_px, Some(26.67));
    assert_eq!(style_at(&layout, 80, 1).unwrap().size_px, Some(37.33));
    assert_eq!(style_at(&layout, 81, 1).unwrap().family.as_deref(), Some("Meiryo UI"));
    assert_eq!(style_at(&layout, 82, 1).unwrap().family.as_deref(), Some("Yu Gothic"));
    assert_eq!(style_at(&layout, 83, 1).unwrap().family.as_deref(), Some("Arial"));
    assert_eq!(style_at(&layout, 84, 1).unwrap().color.as_deref(), Some("#0000FF"));
    assert!(style_at(&layout, 85, 1).unwrap().color.is_some());
    assert!(style_at(&layout, 86, 1).unwrap().color.is_some());

    let top = style_at(&layout, 90, 1).unwrap().border.as_ref().unwrap();
    assert_eq!(top.top.as_ref().unwrap().color.as_deref(), Some("#FF0000"));
    assert!(top.left.is_none() && top.bottom.is_none());
    let bottom = style_at(&layout, 91, 1).unwrap().border.as_ref().unwrap();
    assert_eq!(bottom.bottom.as_ref().unwrap().color.as_deref(), Some("#0000FF"));
    let left = style_at(&layout, 92, 1).unwrap().border.as_ref().unwrap();
    assert_eq!(left.left.as_ref().unwrap().line, "double");
    let right = style_at(&layout, 93, 1).unwrap().border.as_ref().unwrap();
    assert_eq!(right.right.as_ref().unwrap().line, "dashed");

    assert_eq!(style_at(&layout, 97, 1).unwrap().format.as_deref(), Some("0"));
    assert_eq!(style_at(&layout, 98, 1).unwrap().format.as_deref(), Some("#,##0.00"));
    assert_eq!(style_at(&layout, 99, 1).unwrap().format.as_deref(), Some("0.00%"));
    assert_eq!(style_at(&layout, 100, 1).unwrap().format.as_deref(), Some("0.00E+00"));
    assert_eq!(style_at(&layout, 101, 1).unwrap().format.as_deref(), Some("# ?/?"));
    assert_eq!(style_at(&layout, 102, 1).unwrap().format.as_deref(), Some("# ??/??"));
    assert_eq!(style_at(&layout, 107, 1).unwrap().format.as_deref(), Some("##0.0E+0"));

    assert_eq!(style_at(&layout, 111, 1).unwrap().format.as_deref(), Some("d-mmm-yy"));
    assert_eq!(style_at(&layout, 114, 1).unwrap().format.as_deref(), Some("h:mm AM/PM"));
    assert_eq!(style_at(&layout, 119, 1).unwrap().format.as_deref(), Some("mm:ss"));
    assert_eq!(style_at(&layout, 120, 1).unwrap().format.as_deref(), Some("[h]:mm:ss"));
    assert_eq!(
        style_at(&layout, 125, 1).unwrap().format.as_deref(),
        Some("yyyy\"年\"m\"月\"d\"日\"")
    );
    assert_eq!(
        style_at(&layout, 137, 1).unwrap().format.as_deref(),
        Some("m\"月\"d\"日\"")
    );

    assert_eq!(style_at(&layout, 142, 1).unwrap().reading_order, Some(1));
    assert_eq!(style_at(&layout, 143, 1).unwrap().reading_order, Some(2));
    assert_eq!(style_at(&layout, 144, 1).unwrap().rotation, -90);
    assert_eq!(style_at(&layout, 145, 1).unwrap().vertical, Some("middle"));
    assert_eq!(style_at(&layout, 147, 1).unwrap().indent, 1);
    assert_eq!(style_at(&layout, 148, 1).unwrap().indent, 2);
    assert_eq!(style_at(&layout, 149, 1).unwrap().justify_last_line, None);

    for r in 154..=158 {
        for c in 0..10 {
            assert!(
                style_at(&layout, r, c).is_some_and(|style| style.fill.is_some()),
                "theme cell {r},{c}"
            );
        }
    }
    for r in 162..=169 {
        for c in 0..8 {
            assert!(
                style_at(&layout, r, c).is_some_and(|style| style.fill.is_some()),
                "indexed cell {r},{c}"
            );
        }
    }
    assert_eq!(style_at(&layout, 163, 4).unwrap().fill.as_deref(), Some("#0000FF"));
}

#[test]
fn reads_the_icons_sheet() {
    let Some(layout) = sample("Icons") else { return };
    assert_eq!(layout.icons.len(), 170);
    let families: Vec<&str> = layout.icons.iter().map(|icon| icon.family.as_str()).collect();
    for family in [
        "3Arrows",
        "3ArrowsGray",
        "4Arrows",
        "4ArrowsGray",
        "5Arrows",
        "5ArrowsGray",
        "3TrafficLights1",
        "3TrafficLights2",
        "4TrafficLights",
        "3Flags",
        "3Signs",
        "3Symbols",
        "3Symbols2",
        "4Rating",
        "5Rating",
        "5Quarters",
        "4RedToBlack",
    ] {
        assert!(families.contains(&family), "the {family} family should be read");
    }
}

#[test]
fn reads_the_styles_sheet() {
    let Some(layout) = sample("Styles") else { return };

    // Fonts.
    assert!(style_at(&layout, 3, 1).unwrap().bold);
    assert!(style_at(&layout, 4, 1).unwrap().italic);
    assert_eq!(style_at(&layout, 5, 1).unwrap().underline, Some("single"));
    assert_eq!(style_at(&layout, 6, 1).unwrap().underline, Some("double"));
    assert!(style_at(&layout, 7, 1).unwrap().strike);
    assert_eq!(style_at(&layout, 8, 1).unwrap().vert_align, Some("superscript"));
    assert_eq!(style_at(&layout, 9, 1).unwrap().vert_align, Some("subscript"));
    assert_eq!(style_at(&layout, 10, 1).unwrap().size_px, Some(24.0));
    assert_eq!(style_at(&layout, 11, 1).unwrap().color.as_deref(), Some("#C00000"));
    assert!(
        style_at(&layout, 12, 1).unwrap().color.is_some(),
        "the theme colour should resolve"
    );
    assert_eq!(style_at(&layout, 13, 1).unwrap().family.as_deref(), Some("Consolas"));

    // Number formats, built in and custom.
    assert_eq!(style_at(&layout, 15, 1).unwrap().format.as_deref(), Some("0.00"));
    assert_eq!(style_at(&layout, 16, 1).unwrap().format.as_deref(), Some("#,##0"));
    assert_eq!(style_at(&layout, 17, 1).unwrap().format.as_deref(), Some("0%"));
    assert_eq!(style_at(&layout, 22, 1).unwrap().format.as_deref(), Some("#,##0.000"));
    assert_eq!(
        style_at(&layout, 23, 1).unwrap().format.as_deref(),
        Some("yyyy\"年\"m\"月\"d\"日\"")
    );
    assert_eq!(style_at(&layout, 24, 1).unwrap().format.as_deref(), Some("0.0\" kg\""));
    assert_eq!(
        style_at(&layout, 25, 1).unwrap().format.as_deref(),
        Some("[Red]#,##0;[Blue]\\-#,##0")
    );

    // Alignment, rotation and the stacked form.
    assert_eq!(style_at(&layout, 28, 1).unwrap().horizontal, Some("left"));
    assert_eq!(style_at(&layout, 31, 1).unwrap().horizontal, Some("justify"));
    // Excel rewrote centerContinuous as plain center when it saved the file;
    // the parser's own unit test above still covers centerContinuous itself.
    assert_eq!(style_at(&layout, 33, 1).unwrap().horizontal, Some("center"));
    assert_eq!(style_at(&layout, 34, 1).unwrap().vertical, Some("top"));
    assert!(style_at(&layout, 37, 1).unwrap().wrap);
    assert!(style_at(&layout, 38, 1).unwrap().shrink);
    assert_eq!(style_at(&layout, 39, 1).unwrap().indent, 2);
    assert_eq!(style_at(&layout, 40, 1).unwrap().rotation, 45);
    assert_eq!(style_at(&layout, 41, 1).unwrap().rotation, 90);
    assert_eq!(style_at(&layout, 42, 1).unwrap().rotation, -45);
    assert!(style_at(&layout, 43, 1).unwrap().stacked);
    assert_eq!(style_at(&layout, 44, 1).unwrap().justify_last_line, Some(true));

    // Border line types and the diagonal pair.
    let hair = style_at(&layout, 47, 1).unwrap().border.as_ref().unwrap();
    assert_eq!(hair.left.as_ref().unwrap().line, "hair");
    let double = style_at(&layout, 59, 1).unwrap().border.as_ref().unwrap();
    assert_eq!(double.left.as_ref().unwrap().line, "double");
    let up = style_at(&layout, 60, 1).unwrap().border.as_ref().unwrap();
    assert!(up.diagonal_up && !up.diagonal_down);
    assert_eq!(up.diagonal.as_ref().unwrap().line, "solid");
    let both = style_at(&layout, 62, 1).unwrap().border.as_ref().unwrap();
    assert!(both.diagonal_up && both.diagonal_down);

    // Fills: rgb, theme and indexed all resolve to a colour.
    assert_eq!(style_at(&layout, 65, 1).unwrap().fill.as_deref(), Some("#00B050"));
    assert!(
        style_at(&layout, 66, 1).unwrap().fill.is_some(),
        "the theme fill should resolve"
    );
    assert_eq!(style_at(&layout, 67, 1).unwrap().fill.as_deref(), Some("#0000FF"));

    // Rich text runs, which only a shared string carries.
    let rich = layout
        .rich_cells
        .iter()
        .find(|cell| (cell.row, cell.col) == (71, 1))
        .expect("the rich cell should be read");
    assert_eq!(rich.runs.len(), 3);
    assert_eq!(rich.runs[0].text, "Bold red");
    assert_eq!(rich.runs[0].color.as_deref(), Some("#C00000"));
    assert_eq!(rich.runs[0].font.as_ref().and_then(|font| font.bold), Some(true));
    assert_eq!(rich.runs[2].font.as_ref().and_then(|font| font.italic), Some(true));
}

/// Excel's styling runs one level deeper than cell → row → column: every
/// `cellXfs` entry carries an `xfId` into `cellStyleXfs` and an `apply…`
/// flag per property. A format that says `applyFont="0"` is asking for the
/// named style's font and leaving its own `fontId` behind as a leftover —
/// which is how a heading built on a named style came out as body text.
///
/// Each property is decided on its own, and the two directions are told
/// apart by their values: the named style is bold 22pt on red, and every
/// entry below that declares its own carries the plain font and green.
#[test]
fn a_cell_format_borrows_the_properties_of_the_named_style_it_points_at() {
    let xml = r#"<styleSheet>
            <fonts count="2">
                <font><sz val="11"/><name val="Calibri"/></font>
                <font><b/><sz val="22"/><name val="Calibri"/></font>
            </fonts>
            <fills count="3">
                <fill><patternFill patternType="none"/></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill>
            </fills>
            <borders count="1"><border/></borders>
            <cellStyleXfs count="2">
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="1" fillId="1" borderId="0"/>
            </cellStyleXfs>
            <cellXfs count="5">
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1" applyFont="0" applyFill="0"/>
                <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="1"/>
                <xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="1" applyFont="0" applyFill="1"/>
                <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="1" applyFont="1" applyFill="0"/>
            </cellXfs>
        </styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);
    let default_font_px = points_to_font_px(11.0);
    let style = |index: usize| styles.cell_style(index, default_font_px).expect("a styled entry");

    // Both declined, so both come from the named style.
    let borrowed = style(1);
    assert!(borrowed.bold);
    assert_eq!(borrowed.size_px, Some(29.33));
    assert_eq!(borrowed.fill.as_deref(), Some("#FF0000"));

    // No flag at all: the entry's own ids stand. This is how a producer
    // that is not Excel writes its formats, and inheriting here would empty
    // most of a workbook's styling.
    let own = style(2);
    assert!(own.bold, "its own font is the 22pt one");
    assert_eq!(own.fill.as_deref(), Some("#00FF00"));

    // One of each on the same entry — the font is declined and the fill is
    // not — so the two must resolve in opposite directions.
    let mixed = style(3);
    assert!(mixed.bold, "the named style's bold font");
    assert_eq!(mixed.fill.as_deref(), Some("#00FF00"), "its own fill");

    let other_way = style(4);
    assert!(other_way.bold, "its own bold font");
    assert_eq!(other_way.fill.as_deref(), Some("#FF0000"), "the named fill");
}

/// `<i/>`, `<u/>` and `<strike/>` are the three font properties nothing
/// read — 44, 42 and 23 of the 60 corpus workbooks use them, and every one
/// of those cells drew plain. Presence is "on"; `val` is written only to
/// turn one *off* or to pick the double underline.
#[test]
fn reads_the_font_properties_that_are_on_by_presence() {
    let xml = r#"<styleSheet>
            <fonts count="5">
                <font><sz val="11"/><name val="Calibri"/></font>
                <font><i/></font>
                <font><u/></font>
                <font><u val="double"/><strike/></font>
                <font><b val="0"/><i val="0"/><u val="none"/></font>
            </fonts>
            <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellXfs count="5">
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="1" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="2" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="3" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="4" fillId="0" borderId="0"/>
            </cellXfs>
        </styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);
    let default_font_px = points_to_font_px(11.0);
    let style = |index: usize| styles.cell_style(index, default_font_px).expect("a styled entry");

    let italic = style(1);
    assert!(italic.italic);
    assert!(!italic.strike);
    assert_eq!(italic.underline, None);

    let underlined = style(2);
    assert_eq!(underlined.underline, Some("single"));
    assert!(!underlined.italic);

    // `val` picks the double line, and the two elements are independent.
    let doubled = style(3);
    assert_eq!(doubled.underline, Some("double"));
    assert!(doubled.strike);

    // Turning all three off leaves nothing to draw, which is what proves
    // the zeroes were read — an unread `<b val="0"/>` would leave it bold.
    assert!(styles.cell_style(4, default_font_px).is_none());
}

/// The accounting underline is the same one or two rules as `single` and
/// `double` but spans the cell instead of the text, and justified text is
/// not "left". Both used to collapse into the ordinary form.
#[test]
fn keeps_accounting_underlines_and_justified_text_apart() {
    let xml = r#"<styleSheet>
            <fonts count="3">
                <font><sz val="11"/><name val="Calibri"/></font>
                <font><u val="singleAccounting"/></font>
                <font><u val="doubleAccounting"/></font>
            </fonts>
            <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellXfs count="5">
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="1" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="2" fillId="0" borderId="0"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0">
                    <alignment horizontal="distributed" wrapText="1"/>
                </xf>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0">
                    <alignment horizontal="justify" justifyLastLine="0"/>
                </xf>
            </cellXfs>
        </styleSheet>"#;
    let styles = parse_styles(xml, Palette::EMPTY);
    let default_font_px = points_to_font_px(11.0);
    let style = |index: usize| styles.cell_style(index, default_font_px).expect("a styled entry");

    let single = style(1);
    assert_eq!(single.underline, Some("single"));
    assert!(single.underline_accounting, "the rule spans the cell");

    let double = style(2);
    assert_eq!(double.underline, Some("double"));
    assert!(double.underline_accounting);

    let distributed = style(3);
    assert_eq!(distributed.horizontal, Some("distributed"));
    // Excel's own files write no attribute and stretch the last line.
    assert_eq!(distributed.justify_last_line, None);

    let justified = style(4);
    assert_eq!(justified.horizontal, Some("justify"));
    assert_eq!(justified.justify_last_line, Some(false));
}

/// Which sheet the file was saved on, where its cursor was, and the view it
/// was in — the three things that decide what a reader opens on.
#[test]
fn reads_where_a_sheet_was_left() {
    let xml = r#"<worksheet>
            <sheetViews>
                <sheetView tabSelected="1" view="pageBreakPreview" zoomScale="60">
                    <selection activeCell="D5" sqref="D5:E7"/>
                </sheetView>
            </sheetViews>
            <sheetData/>
            <customSheetViews>
                <customSheetView>
                    <pane state="frozen" ySplit="7" activePane="bottomLeft"/>
                    <selection pane="bottomLeft" activeCell="BV45"/>
                </customSheetView>
            </customSheetViews>
        </worksheet>"#;
    let state = sheet_state(xml);
    assert!(state.selected);
    assert_eq!(state.view.as_deref(), Some("pageBreakPreview"));
    let selection = state.selection.expect("a saved cursor");
    assert_eq!(selection.active, [4, 3]);
    assert_eq!(
        selection.areas,
        vec![MergeRect {
            row: 4,
            col: 3,
            rows: 3,
            cols: 2,
        }]
    );
}

/// A sheet with no saved cursor must not borrow the one in a custom view.
#[test]
fn an_empty_sheet_view_has_no_selection() {
    let xml = r#"<worksheet>
            <sheetViews><sheetView workbookViewId="0"/></sheetViews>
            <sheetData/>
            <customSheetViews><customSheetView>
                <selection activeCell="C3" sqref="C3"/>
            </customSheetView></customSheetViews>
        </worksheet>"#;
    assert_eq!(sheet_state(xml).selection, None);
}

/// Thirteen border styles are thirteen different lines; six of them used to
/// come out as the same dashes.
#[test]
fn every_border_style_keeps_its_own_pattern() {
    let names = [
        "hair",
        "dotted",
        "dashed",
        "dashDot",
        "dashDotDot",
        "slantDashDot",
        "mediumDashed",
        "mediumDashDot",
        "mediumDashDotDot",
    ];
    let mut seen: Vec<&str> = Vec::new();
    for name in names {
        let line = edge_style(name).expect(name).line;
        assert!(!seen.contains(&line), "{name} shares {line}");
        seen.push(line);
    }
}

#[test]
fn resolves_every_way_a_colour_can_be_written() {
    fn element(xml: &str) -> BytesStart<'static> {
        let mut reader = XmlReader::from_str(xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => return e.into_owned(),
                Ok(Event::Eof) => panic!("no element in {xml}"),
                Ok(_) => {}
                Err(e) => panic!("{e}"),
            }
        }
    }
    let theme = theme_slots(&HashMap::from([
        ("lt1".to_owned(), "#FFFFFF".to_owned()),
        ("dk1".to_owned(), "#000000".to_owned()),
        ("accent5".to_owned(), "#5B9BD5".to_owned()),
    ]));
    let palette = Palette {
        theme: &theme,
        indexed: &[],
    };

    // Literal.
    assert_eq!(
        color_of(&element(r#"<color rgb="FF808080"/>"#), palette).as_deref(),
        Some("#808080")
    );
    // Plain borders are written as "automatic", which Excel draws black.
    assert_eq!(
        color_of(&element(r#"<color auto="1"/>"#), palette).as_deref(),
        Some("#000000")
    );
    // The legacy palette; 12 is blue, 8 is black, 64 is automatic.
    assert_eq!(
        color_of(&element(r#"<color indexed="12"/>"#), palette).as_deref(),
        Some("#0000FF")
    );
    assert_eq!(
        color_of(&element(r#"<color indexed="8"/>"#), palette).as_deref(),
        Some("#000000")
    );
    // 31 is the pale blue these design documents fill their headings with,
    // and it is the one slot the palette is easy to get wrong: read from a
    // neighbouring entry it comes out grey and the fill looks plausible.
    assert_eq!(
        color_of(&element(r#"<color indexed="31"/>"#), palette).as_deref(),
        Some("#CCCCFF")
    );
    assert_eq!(
        color_of(&element(r#"<color indexed="64"/>"#), palette).as_deref(),
        Some("#000000")
    );
    // Theme slots are indexed from lt1, not from the order theme1.xml lists.
    assert_eq!(
        color_of(&element(r#"<color theme="1"/>"#), palette).as_deref(),
        Some("#000000")
    );
    assert_eq!(
        color_of(&element(r#"<color theme="0"/>"#), palette).as_deref(),
        Some("#FFFFFF")
    );
    // Nothing resolvable still falls back to the grid's own colour.
    assert_eq!(color_of(&element(r#"<color theme="9"/>"#), palette), None);
}

#[test]
fn theme_system_colours_read_lastclr_not_the_system_name() {
    let scheme = parse_theme(
        r#"<a:theme><a:themeElements><a:clrScheme name="Office">
               <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
               <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
               <a:dk2><a:srgbClr val="44546A"/></a:dk2>
               </a:clrScheme></a:themeElements></a:theme>"#,
    );
    assert_eq!(scheme.get("dk1").map(String::as_str), Some("#000000"));
    // "window" is six characters long, which a length-only check on hex
    // would accept — and it then tinted to black instead of grey.
    assert_eq!(scheme.get("lt1").map(String::as_str), Some("#FFFFFF"));
    assert_eq!(scheme.get("dk2").map(String::as_str), Some("#44546A"));
}

#[test]
fn colours_that_are_not_hex_are_rejected() {
    assert_eq!(parse_color("window"), None);
    assert_eq!(parse_color("windowText"), None);
    assert_eq!(parse_color(""), None);
    assert_eq!(parse_color("FF808080").as_deref(), Some("#808080"));
}

#[test]
fn tint_lightens_and_darkens() {
    // Whites and blacks are the easy cases to reason about.
    assert_eq!(tint("#000000".to_owned(), Some("1".to_owned())), "#FFFFFF");
    assert_eq!(tint("#FFFFFF".to_owned(), Some("-1".to_owned())), "#000000");
    // A tint of zero changes nothing, and neither does a missing one.
    assert_eq!(tint("#5B9BD5".to_owned(), Some("0".to_owned())), "#5B9BD5");
    assert_eq!(tint("#5B9BD5".to_owned(), None), "#5B9BD5");
    // Lightening a blue keeps its hue and raises its luminance.
    let lighter = tint("#5B9BD5".to_owned(), Some("0.8".to_owned()));
    assert_eq!(lighter, "#DEEBF7");
}

#[test]
fn ranks_borders_so_the_heavier_shared_edge_wins() {
    assert!(edge_style("thick").unwrap().rank > edge_style("thin").unwrap().rank);
    assert!(edge_style("medium").unwrap().rank > edge_style("dashed").unwrap().rank);
    assert!(edge_style("double").unwrap().rank > edge_style("thick").unwrap().rank);
    assert!(edge_style("none").is_none());
}

#[test]
fn parses_argb_and_rgb_colours() {
    assert_eq!(parse_color("FF000000").as_deref(), Some("#000000"));
    assert_eq!(parse_color("00FF00").as_deref(), Some("#00FF00"));
    assert_eq!(parse_color("#ABCDEF").as_deref(), Some("#ABCDEF"));
    assert_eq!(parse_color("nope"), None);
}

#[test]
fn plain_sheets_report_no_merges_or_filter() {
    let Some(layout) = sample("Logic") else { return };
    assert!(layout.merges.is_empty());
    assert!(layout.auto_filter.is_none());
}

/// The fallback is the sheet's used range — every cell it formats, with
/// merged ranges folded in during the parse. On a cover sheet whose values
/// stop at row 36, `Ctrl+End` lands on `AW44`, which is what put the page's
/// edge back down on row 44.
#[test]
fn the_print_fallback_is_the_sheets_used_range() {
    let mut layout = SheetLayout::empty();
    // That cover sheet, to scale: formatted out to 44 rows and 49 columns.
    layout.rows = 44;
    layout.cols = 49;

    let area = layout.print_region().expect("a fallback is always there");
    assert_eq!((area.row, area.col, area.rows, area.cols), (0, 0, 44, 49));
}

/// The sheet a print area belongs to is its `localSheetId`, not the name
/// its formula spells out. Every workbook of the corpus has the two
/// agreeing, so this pins the reading that has to hold where they do not:
/// a name rewritten without its formula, and a sheet whose name carries the
/// `!` the formula would have to split on.
#[test]
fn reads_a_print_area_by_the_sheet_it_is_scoped_to() {
    let xml = r#"<workbook>
            <sheets>
                <sheet name="Cover" sheetId="1"/>
                <sheet name="Interface" sheetId="2"/>
                <sheet name="A!B" sheetId="3"/>
            </sheets>
            <definedNames>
                <definedName name="_xlnm.Print_Area" localSheetId="1">Cover!$A$1:$K$20</definedName>
                <definedName name="_xlnm.Print_Area" localSheetId="2">$B$2:$C$5</definedName>
                <definedName name="_xlnm.Print_Area">Cover!$D$4:$E$9</definedName>
                <definedName name="_xlnm.Print_Titles">Cover!$1:$1</definedName>
            </definedNames>
        </workbook>"#;
    let areas = print_area_names(xml);

    // The scope says Interface and the formula still says Cover: the scope wins.
    assert_eq!(areas.get("Interface").map(String::as_str), Some("$A$1:$K$20"));
    // A local name may leave the sheet out of its formula altogether.
    assert_eq!(areas.get("A!B").map(String::as_str), Some("$B$2:$C$5"));
    // A name with no scope says which sheet it is for in the formula.
    assert_eq!(areas.get("Cover").map(String::as_str), Some("$D$4:$E$9"));
    // Only print areas are worth keeping.
    assert_eq!(areas.len(), 3);
}

/// A list validation may name its range instead of spelling it out, and a
/// name scoped to a sheet has to win over the workbook-wide one — the
/// order Excel resolves a cell's formula in.
#[test]
fn a_sheet_sees_the_workbook_names_and_its_own() {
    let xml = r#"<workbook>
            <sheets>
                <sheet name="One" sheetId="1"/>
                <sheet name="Two" sheetId="2"/>
            </sheets>
            <definedNames>
                <definedName name="対象">LIST!$H$2:$H$23</definedName>
                <definedName name="対象" localSheetId="1">LIST!$I$2:$I$3</definedName>
                <definedName name="OnlyTwo" localSheetId="1">One!$A$1</definedName>
            </definedNames>
        </workbook>"#;

    let one = visible_names(xml, "One");
    // The workbook-wide name, until this sheet defines its own.
    assert_eq!(one.get("対象").map(String::as_str), Some("LIST!$H$2:$H$23"));
    assert!(!one.contains_key("OnlyTwo"));

    let two = visible_names(xml, "Two");
    assert_eq!(two.get("対象").map(String::as_str), Some("LIST!$I$2:$I$3"));
    assert_eq!(two.get("OnlyTwo").map(String::as_str), Some("One!$A$1"));
}

/// Excel prints the used range when a sheet defines no `_xlnm.Print_Area`,
/// and shades around it just the same — so the sheets that never had one
/// still grey out past their last cell instead of running white to the edge.
#[test]
fn without_a_print_area_the_used_range_stands_in() {
    let Some(layout) = sample("Summary") else { return };
    let area = layout.print_area.expect("the fallback should stand in");
    assert!(area.rows >= layout.rows && area.cols >= layout.cols);
    // Guards against a vacuous pass on a degenerate sheet.
    assert!(area.rows > 1 && area.cols > 1);
}

/// The paper, the margins and the breaks a sheet prints on all come from
/// the file; Page Break Preview lays the pages out from them.
#[test]
fn reads_the_paper_and_the_breaks_a_sheet_prints_on() {
    let cache = Cache::default();
    let xml = br#"<worksheet>
            <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
            <printOptions horizontalCentered="1" gridLines="1"/>
            <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
            <pageSetup paperSize="9" orientation="landscape" scale="80" fitToWidth="1" fitToHeight="2" pageOrder="overThenDown"/>
            <rowBreaks count="1" manualBreakCount="1"><brk id="5" max="16383" man="1"/></rowBreaks>
            <colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>
            <sheetData/>
        </worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    let setup = &layout.page_setup;

    assert_eq!(setup.paper_size, 9);
    assert!(setup.landscape);
    assert_eq!(setup.scale, 80);
    assert!(setup.fit_to_page, "fitToPage lives on pageSetUpPr");
    assert_eq!((setup.fit_to_width, setup.fit_to_height), (1, 2));
    assert!(setup.page_order_over_then_down);
    assert_eq!(setup.margins.left, 0.7);
    assert_eq!(setup.margins.top, 0.75);
    assert!(setup.print_options.horizontal_centered);
    assert!(setup.print_options.grid_lines);
    assert!(!setup.print_options.headings);
    // `<brk id>` is the row or column the break falls after, counted from 1.
    assert_eq!(setup.row_breaks, vec![4]);
    assert_eq!(setup.col_breaks, vec![2]);
}

/// A stored break is only a page break if it was placed by hand; an
/// automatic one is worked out from the paper and must not be replayed
/// from a stale entry.
#[test]
fn a_break_nobody_placed_is_not_a_page_break() {
    let cache = Cache::default();
    let xml = br#"<worksheet><rowBreaks><brk id="12"/></rowBreaks><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert!(layout.page_setup.row_breaks.is_empty());
}

/// A sheet that turns fit-to-page on and says nothing else fits one page:
/// ECMA-376 defaults `fitToWidth` and `fitToHeight` to one, and Excel
/// leaves both attributes out when they are one.
#[test]
fn fit_to_page_alone_means_one_page() {
    let cache = Cache::default();
    let xml = br#"<worksheet><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><pageSetup paperSize="9" orientation="landscape"/><sheetData/></worksheet>"#;
    let layout = parse_sheet(&xml[..], &cache.styles, &[]).expect("layout");
    assert!(layout.page_setup.fit_to_page);
    assert_eq!(layout.page_setup.fit_to_width, 1);
    assert_eq!(layout.page_setup.fit_to_height, 1);
}

/// `_xlnm.Print_Titles` lists the repeating columns and rows in one
/// formula — each range spelled either `$A:$C` or `$1:$2`, sheet-qualified.
#[test]
fn reads_the_rows_and_columns_every_page_repeats() {
    let xml = r#"<workbook>
            <sheets>
                <sheet name="Cover" sheetId="1"/>
                <sheet name="Body" sheetId="2"/>
            </sheets>
            <definedNames>
                <definedName name="_xlnm.Print_Titles" localSheetId="1">Body!$A:$C,Body!$1:$2</definedName>
            </definedNames>
        </workbook>"#;
    let titles = print_titles(xml, "Body").expect("titles");
    assert_eq!(titles.cols, Some([0, 2]));
    assert_eq!(titles.rows, Some([0, 1]));
    assert!(print_titles(xml, "Cover").is_none());
}

/// Only the strings that colour part of themselves keep their runs, the
/// slots line up with the order the cells index them, and an escaped
/// character inside one is put back so the runs spell the text the cell
/// reports.
#[test]
fn keeps_the_runs_of_a_string_that_colours_a_word() {
    let xml = r#"<sst><si><t>plain</t></si><si><r><rPr><sz val="9"/></rPr><t>a</t></r><r><rPr><color rgb="FFFF0000"/></rPr><t>red</t></r><r><t>w&lt;&gt;ord</t></r></si></sst>"#;
    let runs = rich_strings(xml, Palette::EMPTY);
    assert_eq!(runs.len(), 2, "one slot per <si>, whether or not it is kept");
    assert!(runs[0].is_none(), "a string with no colour is not worth a table entry");
    let list = runs[1].as_ref().expect("the coloured string keeps its runs");
    assert_eq!(list.len(), 3);
    assert_eq!(list[0].color, None);
    assert_eq!(list[1].color.as_deref(), Some("#FF0000"));
    assert_eq!(list[2].color, None);
    let text: String = list.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(text, "aredw<>ord");
}

/// A string written inline keeps its runs the same way a shared one does —
/// the position comes from the cell, since there is no table slot to index.
/// Plain inline text still gets no entry, and a shared string is left to
/// the table.
#[test]
fn keeps_the_runs_of_an_inline_string() {
    let xml = r#"<worksheet><sheetData><row r="2">
            <c r="J5" t="inlineStr"><is><r><rPr><color rgb="FF000000"/></rPr><t>plain </t></r><r><rPr><color rgb="FFFF0000"/></rPr><t>red</t></r></is></c>
            <c r="K5" t="inlineStr"><is><t>plain</t></is></c>
            <c r="L5" t="s"><v>3</v></c>
        </row></sheetData></worksheet>"#;
    let cells = inline_rich_cells(xml, Palette::EMPTY);
    assert_eq!(cells.len(), 1, "only the inline string with formatting is kept");
    assert_eq!((cells[0].row, cells[0].col), (4, 9), "J5, zero-based");
    assert_eq!(cells[0].runs.len(), 2);
    assert_eq!(cells[0].runs[1].color.as_deref(), Some("#FF0000"));
}

/// A run's own `<rPr>` is read, and a string distinguished only by its font
/// keeps its runs — the corpus writes far more of those than of coloured
/// ones: `顧客管理 ▼` makes the marker bold and the breadcrumbs underline
/// their links.
#[test]
fn reads_the_font_a_run_names() {
    let xml = r#"<sst>
            <si><t>plain</t></si>
            <si><r><t>a</t></r><r><rPr><b/><i/><u/><strike/><rFont val="MS Gothic"/><sz val="18"/></rPr><t>b</t></r></si>
            <si><r><rPr><u val="double"/></rPr><t>c</t></r></si>
            <si><r><rPr><b val="0"/><u val="none"/></rPr><t>d</t></r></si>
        </sst>"#;
    let runs = rich_strings(xml, Palette::EMPTY);
    assert_eq!(
        runs.iter().flatten().count(),
        3,
        "a string with no formatting is not worth a table entry"
    );

    let loaded = runs[1].as_ref().expect("the formatted string keeps its runs");
    assert_eq!(loaded[0].font, None, "a run with no rPr takes the cell's font");
    let font = loaded[1].font.as_ref().expect("the second run names a font");
    assert_eq!(font.family.as_deref(), Some("MS Gothic"));
    assert_eq!(font.size_px, Some(24.0), "18pt is 24px");
    assert_eq!(font.bold, Some(true));
    assert_eq!(font.italic, Some(true));
    assert_eq!(font.strike, Some(true));
    assert_eq!(font.underline, Some("single"));

    // An rPr that turns both off has to survive as a decision of its own:
    // dropped, the run would inherit a bold, underlined cell's formatting.
    let off = runs[3].as_ref().and_then(|list| list[0].font.clone()).expect("kept");
    assert_eq!(off.bold, Some(false));
    assert_eq!(off.underline, Some("none"));

    assert_eq!(
        runs[2]
            .as_ref()
            .and_then(|list| list[0].font.as_ref())
            .and_then(|f| f.underline),
        Some("double")
    );
}

/// The tabs a file keeps out of sight: the flag is `state`, and a sheet
/// that says nothing is shown — which is what makes the attribute worth
/// reading rather than assuming.
#[test]
fn reads_the_sheets_the_workbook_hides() {
    let xml = r#"<workbook><sheets>
            <sheet name="Cover" sheetId="1" r:id="rId1"/>
            <sheet name="DFD" sheetId="2" state="hidden" r:id="rId2"/>
            <sheet name="入力規則" sheetId="3" state="veryHidden" r:id="rId3"/>
            <sheet name="Interface" sheetId="4" state="visible" r:id="rId4"/>
        </sheets></workbook>"#;
    let hidden = hidden_in_workbook(xml);
    assert!(hidden.contains("DFD"));
    assert!(hidden.contains("入力規則"), "veryHidden is hidden too");
    assert!(!hidden.contains("Cover"), "no state at all means shown");
    assert!(!hidden.contains("Interface"), "and so does saying visible");
}

/// The style pass has to reach the end of the sheet.
///
/// It used to stop at a ceiling on the number of styled cells it would keep,
/// and every cell past that fell back to its row's default style. On a
/// document that fills its sheet that is invisible through most of the
/// table — the row default carries the same borders — and shows only where
/// the row default has none, which is past the table's right edge. The rows
/// recorded have to reach the sheet's own extent, not some fraction of it.
#[test]
#[ignore = "reads a workbook from the developer's machine"]
fn every_row_of_a_long_sheet_keeps_its_own_style() {
    let Ok(path) = std::env::var("SHEETLENS_XLSX") else {
        return;
    };
    let sheet = std::env::var("SHEETLENS_SHEET").unwrap_or_else(|_| "Spec".to_string());
    let layout = read_cached(&mut Cache::default(), &path, &sheet).expect("layout");

    let deepest = layout.cell_runs.keys().max().map(|row| row + 1).unwrap_or(0);
    assert_eq!(
        deepest, layout.rows,
        "{sheet}: styles stop at row {deepest} of {}",
        layout.rows
    );
}

/// Dumps the coloured-run table a workbook yields, and — the part that
/// matters — whether the cells really report the text those runs are keyed
/// by. The renderer looks a cell's runs up by its own text, so a key no cell
/// reports would leave the feature silently doing nothing.
///
/// Ignored by default: it reads the workbook named by `SHEETLENS_XLSX`.
#[test]
#[ignore = "reads a workbook from the developer's machine"]
fn dump_rich_text() {
    let Ok(path) = std::env::var("SHEETLENS_XLSX") else {
        return;
    };
    let mut book = crate::excel::load(&path).expect("open");
    let mut cache = Cache::default();
    let sheets = book.info.sheets.clone();
    for sheet in &sheets {
        let Ok(layout) = read_cached(&mut cache, &path, &sheet.name) else {
            continue;
        };
        if layout.rich_cells.is_empty() {
            continue;
        }
        println!("--- {} : {} rich cells", sheet.name, layout.rich_cells.len());

        let cells = book
            .cells(&sheet.name, 0, 0, sheet.rows.min(400), sheet.cols.min(64))
            .unwrap_or_default();
        let mut landed = 0;
        for cell in layout.rich_cells.iter().take(5) {
            let text = cells
                .get(cell.row as usize)
                .and_then(|row| row.get(cell.col as usize))
                .map(|value| value.text.as_str())
                .unwrap_or("");
            if !text.is_empty() {
                landed += 1;
            }
            let joined: String = cell.runs.iter().map(|run| run.text.as_str()).collect();
            println!(
                "    ({}, {}) {:?}… — {} runs, cell text {:?}…",
                cell.row + 1,
                cell.col + 1,
                joined.chars().take(28).collect::<String>(),
                cell.runs.len(),
                text.chars().take(28).collect::<String>()
            );
            if joined != text {
                println!(
                    "      runs and text differ: {} vs {} chars",
                    joined.chars().count(),
                    text.chars().count()
                );
            }
            for run in &cell.runs {
                let what: Vec<&str> = [
                    run.font.as_ref().and_then(|f| f.family.as_deref()),
                    run.font.as_ref().and_then(|f| f.underline),
                    run.font
                        .as_ref()
                        .is_some_and(|f| f.bold == Some(true))
                        .then_some("bold"),
                    run.font
                        .as_ref()
                        .is_some_and(|f| f.italic == Some(true))
                        .then_some("italic"),
                    run.font
                        .as_ref()
                        .is_some_and(|f| f.strike == Some(true))
                        .then_some("strike"),
                ]
                .into_iter()
                .flatten()
                .collect();
                println!(
                    "        {:?} — colour {:?}, {:?}",
                    run.text.chars().take(20).collect::<String>(),
                    run.color.as_deref(),
                    what
                );
            }
        }
        let plain = cells.iter().flatten().filter(|cell| !cell.text.is_empty()).count();
        println!(
            "    {landed} of the first 5 rich cells sit on a non-empty cell; {plain} non-empty cells in the window"
        );
    }
}

#[test]
fn parses_a1_references_with_anchors_and_single_cells() {
    let rect = parse_range("A1:C1").unwrap();
    assert_eq!((rect.row, rect.col, rect.rows, rect.cols), (0, 0, 1, 3));

    let single = parse_range("$B$7").unwrap();
    assert_eq!((single.row, single.col, single.rows, single.cols), (6, 1, 1, 1));

    let block = parse_range("B5:B8").unwrap();
    assert_eq!((block.row, block.col, block.rows, block.cols), (4, 1, 4, 1));

    assert!(parse_range("7B").is_none());
    assert!(parse_range("A0").is_none());
}

#[test]
fn unknown_sheet_is_an_error_not_a_panic() {
    if !Path::new(sample_path()).exists() {
        return;
    }
    assert!(read_cached(&mut Cache::default(), sample_path(), "no such sheet").is_err());
}
