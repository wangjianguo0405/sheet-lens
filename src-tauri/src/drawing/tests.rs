use super::*;
use crate::layout::{ColorMod, ThemeStop};

fn solid(color: &str) -> Fill {
    Fill::solid(color.to_owned(), 1.0)
}

fn grid() -> Grid {
    let widths: HashMap<u32, f64> = [(0, 100.0), (1, 200.0)].into_iter().collect();
    let heights: HashMap<u32, f64> = [(0, 20.0)].into_iter().collect();
    Grid::new(2, &widths, 50.0, 10, &heights, 15.0)
}

/// The shape from the design documents: a red pentagon holding a step number.
#[test]
fn reads_a_plain_shape_with_an_explicit_fill() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>47625</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>95250</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>19050</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>28575</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm><a:prstGeom prst="pentagon"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr><xdr:style><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></xdr:style><xdr:txBody><a:bodyPr anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1100" b="1"/><a:t>1</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(shapes.len(), 1);
    let shape = &shapes[0];
    assert_eq!(shape.kind, "pentagon");
    // 47625 EMU is 5px into column 1; 95250 is 10px into row 2.
    assert_eq!((shape.from_col, shape.from_x), (1, 5.0));
    assert_eq!((shape.from_row, shape.from_y), (2, 10.0));
    assert_eq!((shape.to_col, shape.to_x), (2, 2.0));
    assert_eq!((shape.to_row, shape.to_y), (3, 3.0));
    assert_eq!(shape.fill, Some(solid("#FF0000")));
    // An explicit `noFill` line beats the style's `lnRef`.
    assert!(shape.line.is_none());
    let text = shape.text.as_ref().expect("text");
    assert_eq!(text.paras[0][0].text, "1");
    assert!(text.paras[0][0].bold);
    assert_eq!(text.align, "center");
    assert_eq!(text.valign, "middle");
    assert_eq!(text.size_pt, 11.0);
}

/// A callout declares no colours, so its whole appearance comes from the
/// theme: `fillRef` gives the fill, `lnRef` the outline.
#[test]
fn falls_back_to_the_style_refs_and_the_theme() {
    let theme = vec![
        Some("#FFFFFF".to_owned()),
        Some("#000000".to_owned()),
        None,
        None,
        Some("#4472C4".to_owned()),
        Some("#ED7D31".to_owned()),
    ];
    // `accent1` at 50% shade: the shader scales linear light, so the darker
    // result is #2F528F — Excel's own answer for this transform.
    let ln_widths = [0.67, 1.33, 2.0];
    // The `effectRef` names a different accent on purpose: its colour tints a
    // shadow, and reading it as the fill would paint the shape the wrong one.
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="borderCallout2"><a:avLst><a:gd name="adj1" fmla="val 18750"/></a:avLst></a:prstGeom></xdr:spPr><xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent2"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style><xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="800"/><a:t>hi</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &theme, &ln_widths, &HashMap::new(), &[]);
    let shape = &shapes[0];
    assert_eq!(shape.kind, "borderCallout2");
    // The file's own units, hundred-thousandths: the preset formulas divide.
    assert_eq!(shape.adjust, vec![18750.0]);
    assert_eq!(shape.fill, Some(solid("#4472C4")));
    let line = shape.line.as_ref().expect("outline");
    assert_eq!(line.color, "#2F528F");
    // `lnRef idx="2"` takes the second entry of the theme's line widths.
    assert_eq!(line.width, 1.33);
    // The text colour comes from `fontRef`, which points at `lt1`.
    assert_eq!(shape.text.as_ref().unwrap().color, "#FFFFFF".to_owned());
}

/// The DrawingML colour transforms as Excel applies them: `tint` and `shade`
/// work in linear light, `lumMod`/`lumOff`/`satMod` in HSL with the saturation
/// left uncapped. Each value pinned against a shape whose only fill was that
/// one transform on #FFC000 (or #4472C4), exported through Excel's own PDF.
#[test]
fn transforms_a_colour_the_way_excel_does() {
    assert_eq!(transform_color("#FFC000", "tint", 0.67), "#FFD89B");
    assert_eq!(transform_color("#FFC000", "tint", 0.2), "#FFF4E7");
    assert_eq!(transform_color("#FFC000", "shade", 0.8), "#E7AE00");
    assert_eq!(transform_color("#4472C4", "shade", 0.5), "#2F528F");
    assert_eq!(transform_color("#FFC000", "lumMod", 1.1), "#FFC61A");
    assert_eq!(transform_color("#FFC000", "lumOff", 0.2), "#FFD966");
    assert_eq!(transform_color("#FFC000", "satMod", 1.05), "#FFC300");
}

/// A shape that names a style fill and no fill of its own takes the theme's
/// `fillStyleLst` entry: idx 2 is a three-stop gradient on the referenced
/// colour. The chain on accent4 (#FFC000) is the one Excel draws for a
/// "Colored Fill" style — light yellow, not flat orange.
#[test]
fn a_fill_ref_takes_its_gradient_from_the_themes_fill_styles() {
    let mods = |name: &str, value: f64| ColorMod {
        name: name.to_owned(),
        value,
    };
    let fills = vec![
        ThemeFill::default(),
        ThemeFill {
            stops: vec![
                ThemeStop {
                    pos: 0.0,
                    mods: vec![mods("lumMod", 1.1), mods("satMod", 1.05), mods("tint", 0.67)],
                },
                ThemeStop {
                    pos: 0.5,
                    mods: vec![mods("lumMod", 1.05), mods("satMod", 1.03), mods("tint", 0.73)],
                },
                ThemeStop {
                    pos: 1.0,
                    mods: vec![mods("lumMod", 1.05), mods("satMod", 1.09), mods("tint", 0.81)],
                },
            ],
            angle: 90.0,
        },
    ];
    let mut theme = vec![None; 12];
    theme[7] = Some("#FFC000".to_owned());
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="smileyFace"><a:avLst/></a:prstGeom></xdr:spPr><xdr:style><a:lnRef idx="1"><a:schemeClr val="accent4"/></a:lnRef><a:fillRef idx="2"><a:schemeClr val="accent4"/></a:fillRef></xdr:style></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &theme, &[], &HashMap::new(), &fills);
    let fill = shapes[0].fill.as_ref().expect("the style's fill");
    assert_eq!(fill.stops.len(), 3);
    assert_eq!(fill.stops[0].color, "#FFDD9C");
    assert_eq!(fill.color, "#FFDD9C");
    assert_eq!(fill.angle, 90.0);
}

/// A shape with no `to` corner is sized by `<xdr:ext>` instead.
#[test]
fn anchors_a_sized_shape_to_a_second_cell() {
    // 9525 EMU is one pixel: 20px into column 1 of a 100/200px pair lands at
    // 120px, and 80px wide ends 200px into column 1.
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>190500</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="762000" cy="95250"/><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let shape = &shapes[0];
    assert_eq!(shape.kind, "picture");
    assert_eq!(shape.media.as_deref(), Some("rId1"));
    assert_eq!((shape.from_col, shape.from_x), (0, 20.0));
    // 20px + 80px = 100px, exactly column 1's left edge.
    assert_eq!((shape.to_col, shape.to_x), (1, 0.0));
    assert_eq!((shape.to_row, shape.to_y), (0, 10.0));
    // The anchor's own box travels with the shape too: the renderer draws that
    // size outright rather than re-deriving it from the cells.
    assert_eq!(shape.size, Some((80.0, 10.0)));
}

/// A `twoCellAnchor` names both corners, so its box is the cells themselves and
/// no fixed size travels with it.
#[test]
fn a_two_cell_anchor_carries_no_size() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/><xdr:stretch/></xdr:blipFill></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert!(shapes[0].size.is_none());
}

/// `srcRect` cuts a fraction off each side of a picture before it is
/// stretched into its anchor.
#[test]
fn reads_the_part_of_a_picture_that_is_cut_away() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="9525" cy="9525"/><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/><a:srcRect t="26517" b="-2"/><a:stretch/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let crop = shapes[0].crop.expect("crop");
    assert!((crop[1] - 0.26517).abs() < 1e-9);
    assert!((crop[3] + 0.00002).abs() < 1e-9);
    assert_eq!((crop[0], crop[2]), (0.0, 0.0));
}

/// A `oneCellAnchor` names no second corner; its `ext` has to be walked back
/// into one. A column or row wider than the default is still a single column or
/// row, and the walk-back used to step over it with the default size — a
/// picture anchored in a 112-character column landed eleven columns to its
/// right, and one in a 195 pt row twelve rows too low (2026-12-08).
#[test]
fn a_one_cell_anchor_walks_back_into_a_wide_column_and_a_tall_row() {
    let widths: HashMap<u32, f64> = [(0, 790.0)].into_iter().collect();
    let heights: HashMap<u32, f64> = [(4, 260.0)].into_iter().collect();
    let grid = Grid::new(2, &widths, 61.0, 26, &heights, 20.0);
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="6667500" cy="2371725"/><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/><xdr:stretch/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid, &[], &[], &HashMap::new(), &[]);
    let shape = &shapes[0];
    assert_eq!((shape.to_col, shape.to_x), (0, 700.0));
    assert_eq!((shape.to_row, shape.to_y), (4, 249.0));
}

/// Past the sheet's own extent the walk-back still extrapolates with the
/// default size, so a picture anchored beyond the used range keeps a corner.
#[test]
fn a_one_cell_anchor_past_the_sheet_extrapolates_with_the_default() {
    let grid = Grid::new(2, &HashMap::new(), 50.0, 10, &HashMap::new(), 20.0);
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:oneCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="190500" cy="95250"/><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/><xdr:stretch/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid, &[], &[], &HashMap::new(), &[]);
    let shape = &shapes[0];
    // 20px wide and 10px tall from column 5, row 12: both rows and columns
    // past the sheet's own 2 and 10 run on the 50px and 20px defaults.
    assert_eq!((shape.to_col, shape.to_x), (5, 20.0));
    assert_eq!((shape.to_row, shape.to_y), (12, 10.0));
}

/// A file can size columns and rows the used range never reaches, and the
/// renderer draws those sizes once a drawing stretches the sheet's extent to
/// them. The walk-back used the default size for every one of them, which put
/// a picture's far corner many columns out; the renderer then stretched the
/// picture into the wider box — on a sheet used through H, a 1920px picture
/// came out half again as wide as its own `ext` (2026-12-10).
#[test]
fn a_one_cell_anchor_uses_sizes_declared_past_the_used_range() {
    // Used through column 1 and row 1; columns 2..=5 and row 4 are sized.
    let widths: HashMap<u32, f64> = [(0, 50.0), (1, 50.0), (2, 100.0), (3, 100.0), (4, 100.0), (5, 100.0)]
        .into_iter()
        .collect();
    let heights: HashMap<u32, f64> = [(4, 100.0)].into_iter().collect();
    let grid = Grid::new(2, &widths, 10.0, 2, &heights, 20.0);
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1428750" cy="1428750"/><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/><xdr:stretch/></xdr:blipFill></xdr:pic></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid, &[], &[], &HashMap::new(), &[]);
    let shape = &shapes[0];
    // 150px right of column 1's left edge (50) ends at 200, column 3's left
    // edge — not column 12, where the 10px default would have walked it.
    assert_eq!((shape.to_col, shape.to_x), (3, 0.0));
    // 150px below row 1's top (20) ends 90px into the 100px row 4 — not
    // eight rows past it on the default.
    assert_eq!((shape.to_row, shape.to_y), (4, 90.0));
}

/// A shape inside a group is placed by the group's child coordinate space,
/// as a fraction of the group's anchor box — nested groups compose, and the
/// fractions are what the renderer resolves against the real column widths.
#[test]
fn places_a_grouped_shape_in_its_group() {
    // The group fills the anchor (col 0 to col 1 = 100px); its child space
    // is 200×100, and the ellipse sits at (150, 50) sized 50×50 in it.
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="190500"/><a:chOff x="100" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:spPr><a:xfrm><a:off x="150" y="50"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:grpSp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(shapes.len(), 1);
    let group = shapes[0].group.as_ref().expect("in a group");
    assert_eq!((group.from_col, group.from_x), (0, 0.0));
    assert_eq!((group.to_col, group.to_x), (1, 0.0));
    assert!((group.fx - 0.25).abs() < 1e-9);
    assert!((group.fy - 0.5).abs() < 1e-9);
    assert!((group.fw - 0.25).abs() < 1e-9);
    assert!((group.fh - 0.5).abs() < 1e-9);
}

/// A group's sized anchor belongs to the group: the shapes inside are placed by
/// their frame within it and must not be drawn at the whole group's size.
#[test]
fn a_grouped_shape_does_not_take_the_groups_size() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="190500"/><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="190500"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:grpSp></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(shapes.len(), 1);
    assert!(shapes[0].group.is_some());
    assert!(shapes[0].size.is_none());
}

/// A group on a sized anchor carries the anchor's own box: the renderer draws
/// the group at that size instead of measuring it from the cells, whose widths
/// the parser only approximates. Without it a 1202px picture in a wide
/// character column was stretched to the real column widths (2026-12-30).
#[test]
fn a_grouped_shape_carries_the_groups_sized_anchor() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="190500"/><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="190500"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:grpSp></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(
        shapes[0].group.as_ref().and_then(|group| group.anchor_size),
        Some((100.0, 20.0))
    );
}

/// A group on a two-cell anchor is the two cells, so it names no fixed size.
#[test]
fn a_two_cell_group_names_no_fixed_size() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="190500"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:grpSp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(shapes[0].group.as_ref().and_then(|group| group.anchor_size), None);
}

/// A group inside a sized-anchor group keeps the outer anchor's box.
#[test]
fn a_nested_group_keeps_the_outer_sized_anchor() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="190500"/><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="190500"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="50" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="50"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:grpSp></xdr:grpSp></xdr:oneCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(
        shapes[0].group.as_ref().and_then(|group| group.anchor_size),
        Some((100.0, 20.0))
    );
}

/// A group inside a group maps through both coordinate spaces.
#[test]
fn composes_a_nested_group() {
    // Outer child space 200×100; inner group at x=50 spanning half of it;
    // the child fills the inner group horizontally and half of it down.
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="190500"/><a:chOff x="0" y="0"/><a:chExt cx="200" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="50" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="50"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:grpSp></xdr:grpSp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let group = shapes[0].group.as_ref().expect("in a group");
    assert!((group.fx - 0.25).abs() < 1e-9);
    assert!((group.fy - 0.0).abs() < 1e-9);
    assert!((group.fw - 0.5).abs() < 1e-9);
    assert!((group.fh - 0.5).abs() < 1e-9);
}

/// `lstStyle` holds defaults; a run's own `rPr` beats them, and the
/// attributes a run omits are inherited rather than switched off — the
/// buttons in the design documents read 8pt bold dark grey, while their
/// `lstStyle` says 12pt white bold.
#[test]
fn a_run_beats_the_list_style_it_inherits_from() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1200" b="1"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr sz="800"><a:solidFill><a:srgbClr val="616466"/></a:solidFill><a:latin typeface="メイリオ"/></a:rPr><a:t>x</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let theme = vec![Some("#FFFFFF".to_owned()), None, None];
    let shapes = parse(xml, &grid(), &theme, &[], &HashMap::new(), &[]);
    let text = shapes[0].text.as_ref().expect("text");
    assert_eq!(text.size_pt, 8.0);
    assert_eq!(text.color, "#616466");
    let run = &text.paras[0][0];
    assert!(run.bold, "inherited from lstStyle");
    assert_eq!(run.family.as_deref(), Some("メイリオ"));
}

/// `endParaRPr` styles the invisible character that ends a paragraph. Its
/// `solidFill` is not the shape's fill — reading it as one painted a
/// transparent rectangle black, so its black text vanished into it
/// (2026-11-13) — and its colour is not the text's.
#[test]
fn a_paragraph_mark_is_not_a_fill() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr wrap="square"/><a:p><a:pPr algn="r"/><a:r><a:rPr lang="ja-JP" sz="1000"><a:solidFill><a:sysClr val="windowText" lastClr="000000"/></a:solidFill></a:rPr><a:t>a</a:t></a:r></a:p><a:p><a:pPr algn="r"/><a:r><a:rPr lang="ja-JP" sz="1000"><a:solidFill><a:sysClr val="windowText" lastClr="000000"/></a:solidFill></a:rPr><a:t>b</a:t></a:r><a:endParaRPr lang="en-US" sz="1800"><a:solidFill><a:sysClr val="windowText" lastClr="FF0000"/></a:solidFill></a:endParaRPr></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert!(shapes[0].fill.is_none(), "a paragraph mark is not a fill");
    let text = shapes[0].text.as_ref().expect("text");
    assert_eq!(text.size_pt, 10.0);
    assert_eq!(text.color, "#000000", "the run's colour, not the mark's");
    let lines: Vec<String> = text
        .paras
        .iter()
        .map(|para| para.iter().map(|run| run.text.as_str()).collect())
        .collect();
    assert_eq!(lines, vec!["a".to_owned(), "b".to_owned()]);
}

/// `<a:grpFill/>` draws in the group's own fill, which in the design
/// documents is the grey behind their dropdown arrows.
#[test]
fn a_child_can_take_its_groups_fill() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="190500"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></xdr:grpSpPr><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="triangle"><a:avLst/></a:prstGeom><a:grpFill/></xdr:spPr></xdr:sp></xdr:grpSp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(shapes[0].fill.as_ref().map(|fill| fill.color.as_str()), Some("#BFBFBF"));
}

/// `<a:pPr rtl="1">` makes a paragraph's base direction right-to-left, and
/// a paragraph that names none takes the direction `lstStyle` gives.
#[test]
fn reads_the_direction_a_paragraph_flows_in() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr rtl="1"/></a:lstStyle><a:p><a:pPr rtl="1"/><a:r><a:t>a</a:t></a:r></a:p><a:p><a:pPr/><a:r><a:t>b</a:t></a:r></a:p><a:p><a:pPr rtl="0"/><a:r><a:t>c</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let text = shapes[0].text.as_ref().expect("text");
    // The middle paragraph names none, so it takes `lstStyle`'s direction.
    assert_eq!(text.rtl, vec![true, true, false]);
}

/// `algn` belongs to each paragraph; a paragraph that names none takes the
/// alignment `lstStyle` gives, and one value covers a shape whose
/// paragraphs agree.
#[test]
fn reads_each_paragraphs_alignment() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle><a:p><a:pPr algn="l"/><a:r><a:t>a</a:t></a:r></a:p><a:p><a:pPr/><a:r><a:t>b</a:t></a:r></a:p><a:p><a:pPr algn="r"/><a:r><a:t>c</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let text = shapes[0].text.as_ref().expect("text");
    assert_eq!(text.aligns, vec!["left", "center", "right"]);
    assert_eq!(text.align, "left");
}

/// Nothing is repeated when every paragraph agrees.
#[test]
fn leaves_out_alignments_that_all_agree() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:pPr algn="ctr"/><a:r><a:t>a</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:t>b</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let text = shapes[0].text.as_ref().expect("text");
    assert_eq!(text.align, "center");
    assert!(text.aligns.is_empty());
}

/// `bodyPr/@vert` names how the text is stacked or turned; `horz` is the
/// horizontal default written out and reads the same as naming nothing.
#[test]
fn reads_the_direction_a_shape_stacks_its_text_in() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr vert="wordArtVertRtl"/><a:p><a:r><a:t>a</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr vert="horz"/><a:p><a:r><a:t>b</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>c</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert_eq!(shapes[0].text.as_ref().unwrap().vert.as_deref(), Some("wordArtVertRtl"));
    assert_eq!(shapes[1].text.as_ref().unwrap().vert, None);
    assert_eq!(shapes[2].text.as_ref().unwrap().vert, None);
}

/// `lnSpc` sets a paragraph's line spacing as a percentage of the single-line
/// height or as exact points, and a paragraph that names none takes the
/// `lstStyle` default. Space before/after share the same elements and are not
/// line spacing.
#[test]
fn reads_each_paragraphs_line_spacing() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:lnSpc><a:spcPct val="120000"/></a:lnSpc></a:lvl1pPr></a:lstStyle><a:p><a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:t>a</a:t></a:r></a:p><a:p><a:pPr><a:lnSpc><a:spcPts val="1800"/></a:lnSpc></a:pPr><a:r><a:t>b</a:t></a:r></a:p><a:p><a:pPr/><a:r><a:t>c</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let text = shapes[0].text.as_ref().expect("text");
    assert_eq!(
        text.line_spacing,
        vec![
            Some(LineSpacing::Percent { value: 1.5 }),
            Some(LineSpacing::Points { value: 18.0 }),
            Some(LineSpacing::Percent { value: 1.2 }),
        ]
    );
}

/// A shape whose paragraphs name no line spacing carries none at all.
#[test]
fn leaves_out_line_spacing_nobody_names() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr><a:r><a:t>a</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let text = shapes[0].text.as_ref().expect("text");
    assert!(text.line_spacing.is_empty());
}

/// A line's join is miter, round or bevel, and a miter's `lim` is a
/// percentage: 200000 is twice the line width.
#[test]
fn reads_the_join_of_a_line() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="triangle"><a:avLst/></a:prstGeom><a:ln w="127000"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:miter lim="200000"/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="triangle"><a:avLst/></a:prstGeom><a:ln w="127000"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:round/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let miter = shapes[0].line.as_ref().expect("line");
    assert_eq!(miter.join.as_deref(), Some("miter"));
    assert_eq!(miter.miter_limit, Some(2.0));
    let round = shapes[1].line.as_ref().expect("line");
    assert_eq!(round.join.as_deref(), Some("round"));
    assert_eq!(round.miter_limit, None);
}

/// `<a:br/>` is an explicit line break, kept inside its paragraph so the
/// renderer's `pre-wrap` preserves it.
#[test]
fn reads_a_line_break_inside_a_paragraph() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>a</a:t></a:r><a:br/><a:r><a:t>b</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let text = shapes[0].text.as_ref().expect("text");
    assert_eq!(text.paras.len(), 1);
    let joined: String = text.paras[0].iter().map(|run| run.text.as_str()).collect();
    assert_eq!(joined, "a\nb");
}

/// A custom geometry carries its own guides and paths, with points written
/// as numbers or as guide names.
#[test]
fn reads_a_custom_geometry() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:custGeom><a:avLst/><a:gdLst><a:gd name="g1" fmla="*/ h 2 3"/></a:gdLst><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="0" b="0"/><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="g1"/></a:moveTo><a:lnTo><a:pt x="100" y="g1"/></a:lnTo><a:lnTo><a:pt x="50" y="0"/></a:lnTo><a:close/></a:path><a:path w="100" h="100" fill="none" stroke="0"><a:moveTo><a:pt x="0" y="50"/></a:moveTo><a:arcTo wR="40" hR="40" stAng="10800000" swAng="10800000"/></a:path></a:pathLst></a:custGeom></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let shape = &shapes[0];
    assert_eq!(shape.kind, "custom");
    let custom = shape.custom.as_ref().expect("custom geometry");
    assert_eq!(custom.guides.len(), 1);
    assert_eq!(custom.guides[0].name, "g1");
    assert_eq!(custom.guides[0].formula, "*/ h 2 3");
    assert_eq!(custom.paths.len(), 2);

    let first = &custom.paths[0];
    assert_eq!((first.w, first.h), (100.0, 100.0));
    assert_eq!(first.fill, None);
    assert_eq!(first.stroke, None);
    assert_eq!(first.commands.len(), 4);
    assert_eq!(first.commands[0].kind, "moveTo");
    assert_eq!(first.commands[0].points[0], ["0".to_owned(), "g1".to_owned()]);
    assert_eq!(first.commands[3].kind, "close");

    let second = &custom.paths[1];
    assert_eq!(second.fill.as_deref(), Some("none"));
    assert_eq!(second.stroke, Some(false));
    let arc = second.commands[1].arc.as_ref().expect("arc");
    assert_eq!(
        arc,
        &[
            "40".to_owned(),
            "40".to_owned(),
            "10800000".to_owned(),
            "10800000".to_owned()
        ]
    );
}

/// A line without a colour takes the style refs' black — the callout's own
/// case, where every colour comes from the theme.
#[test]
fn a_line_without_a_colour_takes_the_style_refs_black() {
    let theme = vec![Some("#FFFFFF".to_owned()), Some("#0D0D0D".to_owned())];
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="leftBrace"><a:avLst/></a:prstGeom><a:ln w="19050"/></xdr:spPr><xdr:style><a:lnRef idx="1"><a:schemeClr val="dk1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="dk1"/></a:fillRef></xdr:style></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &theme, &[0.5], &HashMap::new(), &[]);
    let shape = &shapes[0];
    assert_eq!(shape.kind, "leftBrace");
    // `fillRef idx="0"` is the style's way of saying "no fill".
    assert!(shape.fill.is_none());
    let line = shape.line.as_ref().expect("outline");
    assert_eq!(line.color, "#0D0D0D");
    assert_eq!(line.width, 2.0);
}

/// `<a:latin typeface>` names the face a shape's text is written in — the
/// design documents' callouts ask for メイリオ and ＭＳ ゴシック, and with
/// nothing reading it they were drawn in whatever the page used. A
/// `+mn-ea`-style name is a slot in the theme's font scheme rather than a
/// font, which is why the parser is handed that scheme.
#[test]
fn reads_the_face_a_run_is_written_in() {
    let fonts: HashMap<String, String> = [
        ("mn-lt".to_owned(), "Calibri".to_owned()),
        ("mn-ea".to_owned(), "メイリオ".to_owned()),
    ]
    .into_iter()
    .collect();
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1100"><a:latin typeface="+mn-lt"/></a:defRPr></a:pPr><a:r><a:rPr sz="1100"><a:latin typeface="ＭＳ ゴシック"/></a:rPr><a:t>a</a:t></a:r><a:r><a:rPr sz="1100"><a:latin typeface="+mn-ea"/></a:rPr><a:t>b</a:t></a:r><a:r><a:rPr sz="1100"/><a:t>c</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &fonts, &[]);
    let text = shapes[0].text.as_ref().expect("the shape has text");
    assert_eq!(text.family.as_deref(), Some("Calibri"), "the paragraph default");
    let runs = &text.paras[0];
    assert_eq!(runs[0].family.as_deref(), Some("ＭＳ ゴシック"));
    assert_eq!(runs[1].family.as_deref(), Some("メイリオ"), "a theme slot");
    assert_eq!(runs[2].family, None, "a run that names none inherits");
}

/// A face carries its own classification — what a viewer should fall back
/// to when the named font is not installed.
#[test]
fn reads_the_classification_of_a_face() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr><a:latin typeface="メイリオ" panose="020B0604030504040204" pitchFamily="50" charset="-128"/><a:ea typeface="ＭＳ ゴシック"/><a:cs typeface="Arial"/></a:rPr><a:t>x</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let run = &shapes[0].text.as_ref().expect("text").paras[0][0];
    assert_eq!(run.panose.as_deref(), Some("020B0604030504040204"));
    assert_eq!(run.charset, Some(-128));
    assert_eq!(run.pitch, Some(50));
    assert_eq!(run.ea.as_deref(), Some("ＭＳ ゴシック"));
    assert_eq!(run.cs.as_deref(), Some("Arial"));
}

/// Excel writes a shape that only *looks* unrotated as a half turn plus both
/// flips. Reading either half alone turns the shape — and its label — the
/// wrong way round, which is what made every callout in the design documents
/// come out upside down.
#[test]
fn reads_a_half_turn_and_its_cancelling_flips() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:xfrm rot="10800000" flipH="1" flipV="1"><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm><a:prstGeom prst="borderCallout2"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let shape = &shapes[0];
    assert_eq!(shape.rot, 180.0);
    assert!(shape.flip_h, "flipH");
    assert!(shape.flip_v, "flipV");
}

/// The callouts in the design documents are filled with a gradient built from
/// three tints of the theme accent, not a flat colour. Reading `gradFill` as
/// "no fill" left every one of them transparent.
#[test]
fn reads_a_gradient_fill_from_its_stops() {
    let theme = vec![
        Some("#FFFFFF".to_owned()),
        Some("#000000".to_owned()),
        None,
        None,
        Some("#4472C4".to_owned()),
    ];
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"><a:tint val="50000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="accent1"/></a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &theme, &[], &HashMap::new(), &[]);
    let fill = shapes[0].fill.as_ref().expect("a gradient fill");
    assert_eq!(fill.stops.len(), 2);
    assert_eq!(fill.stops[0].pos, 0.0);
    assert_eq!(fill.stops[1].pos, 1.0);
    // The second stop is the accent untouched; the first is half a turn
    // towards white, so the two must differ.
    assert_eq!(fill.stops[1].color, "#4472C4");
    assert_ne!(fill.stops[0].color, "#4472C4");
    assert_eq!(fill.color, fill.stops[0].color);
    // 16200000 in 60000ths of a degree is 270, which points straight up.
    assert_eq!(fill.angle, 270.0);
}

#[test]
fn reads_a_radial_gradient_path() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let fill = shapes[0].fill.as_ref().expect("a radial gradient");
    let radial = fill.radial.as_ref().expect("the path");
    assert_eq!(radial.kind, "circle");
    assert_eq!(radial.focus, [0.5, 0.5, 0.5, 0.5]);
    assert_eq!(fill.stops.len(), 2);

    // A linear gradient carries no path of its own.
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    assert!(shapes[0].fill.as_ref().expect("a linear gradient").radial.is_none());
}

#[test]
fn reads_a_pattern_fill_from_its_prst_and_colours() {
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:pattFill prst="ltUpDiag"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFF00"/></a:bgClr></a:pattFill></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let fill = shapes[0].fill.as_ref().expect("a pattern fill");
    let pattern = fill.pattern.as_ref().expect("the pattern itself");
    assert_eq!(pattern.kind, "ltUpDiag");
    assert_eq!(pattern.fg.as_deref(), Some("#FF0000"));
    assert_eq!(pattern.bg.as_deref(), Some("#FFFF00"));
    assert!(fill.stops.is_empty(), "a pattern is not a gradient");
    // The flat colour is the ground, which is what an unknown preset falls
    // back to drawing.
    assert_eq!(fill.color, "#FFFF00");

    // A pattern that names no colours is Excel's automatic black on white.
    let xml = r#"<xdr:wsDr xmlns:xdr="x" xmlns:a="a"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:pattFill prst="pct50"/></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let shapes = parse(xml, &grid(), &[], &[], &HashMap::new(), &[]);
    let pattern = shapes[0]
        .fill
        .as_ref()
        .and_then(|fill| fill.pattern.as_ref())
        .expect("a pattern fill with no colours");
    assert_eq!(pattern.kind, "pct50");
    assert!(pattern.fg.is_none() && pattern.bg.is_none());
}

/// Prints what every sheet's drawing part parsed into.
///
/// The workbook comes from `SHEETLENS_XLSX` rather than a literal: an earlier
/// dump like this hardcoded a path, and a session went into chasing a parser
/// bug that was really the dump reading a different file.
#[test]
#[ignore = "reads a workbook from the developer's machine"]
fn dump_drawings() {
    let Ok(path) = std::env::var("SHEETLENS_XLSX") else {
        return;
    };
    let book = crate::excel::load(&path).expect("open");
    let mut cache = crate::layout::Cache::default();
    for sheet in &book.info.sheets {
        let Ok(layout) = crate::layout::read_cached(&mut cache, &path, &sheet.name) else {
            continue;
        };
        if layout.drawings.is_empty() {
            continue;
        }
        println!("--- {} : {} shapes", sheet.name, layout.drawings.len());
        for shape in layout.drawings.iter().take(40) {
            let text = shape
                .text
                .as_ref()
                .map(|text| {
                    format!(
                        "{}pt {} c{}r{} {:?}",
                        text.size_pt,
                        text.color,
                        text.align,
                        text.valign,
                        text.paras
                            .iter()
                            .map(|para| { para.iter().map(|run| run.text.as_str()).collect::<String>() })
                            .collect::<Vec<_>>()
                            .join(" / ")
                    )
                })
                .unwrap_or_default();
            println!(
                "  {:<15} c{}.{:>4.0} r{}.{:>4.0} → c{}.{:>4.0} r{}.{:>4.0}  rot={:.0}{}{} fill={:?} line={:?} adj={:?} media={:?} text=[{}]",
                shape.kind,
                shape.from_col,
                shape.from_x,
                shape.from_row,
                shape.from_y,
                shape.to_col,
                shape.to_x,
                shape.to_row,
                shape.to_y,
                shape.rot,
                if shape.flip_h { " flipH" } else { "" },
                if shape.flip_v { " flipV" } else { "" },
                shape
                    .fill
                    .as_ref()
                    .map(|fill| format!("{} a{}", fill.color, fill.alpha)),
                shape.line.as_ref().map(|line| format!(
                    "{} {}px {:?} head={:?} tail={:?}",
                    line.color,
                    line.width,
                    line.dash,
                    line.head
                        .as_ref()
                        .map(|a| format!("{}/{}/{}", a.kind, a.width, a.length)),
                    line.tail
                        .as_ref()
                        .map(|a| format!("{}/{}/{}", a.kind, a.width, a.length)),
                )),
                shape.adjust,
                shape
                    .media
                    .as_deref()
                    .map(|media| media.rsplit('/').next().unwrap_or(media)),
                text,
            );
        }
    }
}
