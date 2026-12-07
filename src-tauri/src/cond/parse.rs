use super::*;

/// Reads a sheet's `<conditionalFormatting>` blocks.
///
/// A rule whose operands cannot be read is dropped here rather than at every
/// cell: there is nothing to evaluate it with, and a rule that never fires
/// paints nothing, which is what not being there looks like too.
pub fn rules(xml: &str, palette: Palette) -> Vec<Rule> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut out = Vec::new();

    let mut sqref: Vec<MergeRect> = Vec::new();
    let mut current: Option<Pending> = None;
    let mut in_formula = false;
    let mut formula = String::new();
    // The `x14:id` that links a base rule to its extension settings.
    let mut in_id = false;
    let mut id_text = String::new();
    // Inside `<colorScale>`, `<dataBar>` or `<iconSet>`.
    let mut collecting: Option<Collecting> = None;

    loop {
        buf.clear();
        let event = reader.read_event_into(&mut buf);
        let empty = matches!(event, Ok(Event::Empty(_)));
        match event {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => match element.local_name().as_ref() {
                b"conditionalFormatting" => {
                    sqref = sqref_of(attr(&element, b"sqref").as_deref());
                }
                b"cfRule" => {
                    let pending = pending_rule(&element);
                    // A rule with no children — `duplicateValues` is written that
                    // way — is complete the moment it opens.
                    match pending {
                        Some(pending) if empty => {
                            if let Some(rule) = finish(pending, &sqref) {
                                out.push(rule);
                            }
                        }
                        other => current = other,
                    }
                }
                b"colorScale" if current.is_some() => collecting = Some(Collecting::Scale),
                b"dataBar" if current.is_some() => collecting = Some(Collecting::Bar),
                b"iconSet" if current.is_some() => {
                    collecting = Some(Collecting::Icons);
                    if let Some(current) = current.as_mut() {
                        // The attribute's default, per the schema: a file that
                        // sets the family Excel calls the default writes none.
                        current.family =
                            Some(attr(&element, b"iconSet").unwrap_or_else(|| "3TrafficLights1".to_owned()));
                        current.reverse = flag(attr(&element, b"reverse"));
                    }
                }
                b"cfvo" if collecting.is_some() => {
                    if let (Some(point), Some(current)) = (scale_point(&element), current.as_mut()) {
                        current.points.push(point);
                    }
                }
                b"color" if collecting.is_some() => {
                    if let (Some(color), Some(current)) = (color_of(&element, palette), current.as_mut()) {
                        current.colors.push(color);
                    }
                }
                b"formula" if current.is_some() && !empty => {
                    in_formula = true;
                    formula.clear();
                }
                b"id" if current.is_some() && !empty => {
                    in_id = true;
                    id_text.clear();
                }
                _ => {}
            },
            // A formula's `<` and `>` are written `&lt;` and `&gt;`, and each
            // arrives as an entity of its own.
            Ok(Event::Text(text)) if in_formula => {
                if let Ok(text) = text.xml_content(XmlVersion::default()) {
                    formula.push_str(&text);
                }
            }
            Ok(Event::Text(text)) if in_id => {
                if let Ok(text) = text.xml_content(XmlVersion::default()) {
                    id_text.push_str(&text);
                }
            }
            Ok(Event::GeneralRef(reference)) if in_formula => {
                if let Some(ch) = entity_text(&reference) {
                    formula.push(ch);
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"formula" if in_formula => {
                    in_formula = false;
                    if let Some(current) = current.as_mut() {
                        current.formulas.push(std::mem::take(&mut formula));
                    }
                }
                b"id" if in_id => {
                    in_id = false;
                    if let Some(current) = current.as_mut() {
                        current.x14_id = Some(std::mem::take(&mut id_text).trim().to_owned());
                    }
                }
                b"colorScale" | b"dataBar" | b"iconSet" => collecting = None,
                b"cfRule" => {
                    collecting = None;
                    if let Some(pending) = current.take() {
                        if let Some(rule) = finish(pending, &sqref) {
                            out.push(rule);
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

/// A `<cfRule>` opened but not yet finished: which type it is, and the children
/// read so far.
pub struct Pending {
    pub priority: u32,
    pub stop_if_true: bool,
    pub patch: Option<usize>,
    pub kind: Kind,
    pub formulas: Vec<String>,
    pub points: Vec<ScalePoint>,
    pub colors: Vec<String>,
    pub family: Option<String>,
    pub reverse: bool,
    pub x14_id: Option<String>,
}

/// Which kind of drawing element the rule's children belong to.
#[derive(Clone, Copy, PartialEq, Debug)]
pub enum Collecting {
    Scale,
    Bar,
    Icons,
}

pub enum Kind {
    Expression,
    CellIs(CellOp),
    Text(TextTest, String),
    Duplicate(bool),
    Top { bottom: bool, rank: u32, percent: bool },
    Average { above: bool, equal: bool, deviations: u32 },
    TimePeriod(TimePeriod),
    ColorScale,
    DataBar,
    IconSet,
}

/// An optional OOXML boolean: absent means false.
pub fn flag(value: Option<String>) -> bool {
    value.is_some_and(|v| v == "1" || v == "true")
}

/// The rule a `<cfRule>` element names, if this reader has a way to evaluate it.
/// A rule with no `dxfId` paints no format unless it is a colour scale or a data
/// bar, whose paint is computed from the cell; icon sets stop here.
pub fn pending_rule(element: &quick_xml::events::BytesStart) -> Option<Pending> {
    let patch = attr(element, b"dxfId").and_then(|v| v.parse::<usize>().ok());
    let kind = match attr(element, b"type").as_deref() {
        Some("expression") => Kind::Expression,
        Some("cellIs") => Kind::CellIs(cell_op(&attr(element, b"operator")?)?),
        Some("containsText") => Kind::Text(TextTest::Contains, attr(element, b"text")?),
        Some("notContainsText") => Kind::Text(TextTest::NotContains, attr(element, b"text")?),
        Some("beginsWith") => Kind::Text(TextTest::Begins, attr(element, b"text")?),
        Some("endsWith") => Kind::Text(TextTest::Ends, attr(element, b"text")?),
        Some("duplicateValues") => Kind::Duplicate(true),
        Some("uniqueValues") => Kind::Duplicate(false),
        Some("top10") => Kind::Top {
            bottom: flag(attr(element, b"bottom")),
            rank: attr(element, b"rank").and_then(|v| v.parse().ok()).unwrap_or(10),
            percent: flag(attr(element, b"percent")),
        },
        Some("aboveAverage") => Kind::Average {
            // Absent means above, which is what Excel writes for a rule it
            // created above the average.
            above: !attr(element, b"aboveAverage").is_some_and(|v| v == "0" || v == "false"),
            equal: flag(attr(element, b"equalAverage")),
            deviations: attr(element, b"stdDev")
                .and_then(|v| v.parse::<i32>().ok())
                .map(i32::unsigned_abs)
                .unwrap_or(0),
        },
        Some("timePeriod") => Kind::TimePeriod(TimePeriod::parse(&attr(element, b"timePeriod")?)?),
        Some("colorScale") => Kind::ColorScale,
        Some("dataBar") => Kind::DataBar,
        Some("iconSet") => Kind::IconSet,
        _ => return None,
    };
    if patch.is_none() && !matches!(kind, Kind::ColorScale | Kind::DataBar | Kind::IconSet) {
        return None;
    }
    Some(Pending {
        priority: attr(element, b"priority")
            .and_then(|v| v.parse::<u32>().ok())
            .unwrap_or(u32::MAX),
        stop_if_true: attr(element, b"stopIfTrue").is_some_and(|v| v == "1" || v == "true"),
        patch,
        kind,
        formulas: Vec::new(),
        points: Vec::new(),
        colors: Vec::new(),
        family: None,
        reverse: false,
        x14_id: None,
    })
}

/// One `<cfvo>`: where a colour-scale or data-bar stop sits.
pub fn scale_point(element: &quick_xml::events::BytesStart) -> Option<ScalePoint> {
    let value = attr(element, b"val").and_then(|v| v.parse::<f64>().ok());
    Some(match attr(element, b"type").as_deref()? {
        "min" => ScalePoint::Min,
        "max" => ScalePoint::Max,
        "num" => ScalePoint::Number(value?),
        "percent" => ScalePoint::Percent(value?),
        "percentile" => ScalePoint::Percentile(value?),
        // Excel normalises a middle stop of a colour scale to a formula, and a
        // fixed position there is simply its number.
        "formula" => ScalePoint::Number(value?),
        _ => return None,
    })
}

pub fn finish(pending: Pending, sqref: &[MergeRect]) -> Option<Rule> {
    let matcher = match &pending.kind {
        Kind::Expression => Matcher::Expression(Formula::parse(pending.formulas.first()?)?),
        Kind::CellIs(op) => {
            let first = Formula::parse(pending.formulas.first()?)?;
            let second = match op {
                CellOp::Between | CellOp::NotBetween => Some(Formula::parse(pending.formulas.get(1)?)?),
                _ => None,
            };
            Matcher::CellIs { op: *op, first, second }
        }
        Kind::Text(test, needle) => Matcher::Text {
            test: *test,
            needle: needle.clone(),
        },
        Kind::Duplicate(keep_duplicates) => Matcher::Duplicate {
            keep_duplicates: *keep_duplicates,
        },
        Kind::Top { bottom, rank, percent } => Matcher::Top {
            bottom: *bottom,
            rank: *rank,
            percent: *percent,
        },
        Kind::Average {
            above,
            equal,
            deviations,
        } => Matcher::Average {
            above: *above,
            equal: *equal,
            deviations: *deviations,
        },
        Kind::TimePeriod(period) => Matcher::TimePeriod(*period),
        Kind::ColorScale | Kind::DataBar | Kind::IconSet => Matcher::Always,
    };
    let paint = match pending.kind {
        Kind::ColorScale => {
            if pending.points.len() < 2 || pending.points.len() != pending.colors.len() {
                return None;
            }
            Paint::ColorScale(ColorScale {
                points: pending.points,
                colors: pending.colors,
            })
        }
        Kind::DataBar => {
            let [min, max]: [ScalePoint; 2] = pending.points.clone().try_into().ok()?;
            Paint::DataBar(DataBar {
                color: pending.colors.first()?.clone(),
                negative_color: None,
                points: [min, max],
                axis: Axis::None,
                axis_color: None,
            })
        }
        Kind::IconSet => {
            if pending.points.len() < 2 {
                return None;
            }
            Paint::IconSet(IconSet {
                family: pending.family?,
                points: pending.points,
                reverse: pending.reverse,
            })
        }
        _ => Paint::Dxf(pending.patch?),
    };
    Some(Rule {
        priority: pending.priority,
        stop_if_true: pending.stop_if_true,
        paint,
        ranges: sqref.to_vec(),
        matcher,
        x14_id: pending.x14_id,
    })
}

/// `sqref` holds one or more A1 ranges, space separated.
pub fn sqref_of(sqref: Option<&str>) -> Vec<MergeRect> {
    sqref
        .unwrap_or_default()
        .split_whitespace()
        .filter_map(parse_range)
        .collect()
}

/// What an `<x14:dataBar>` adds to a bar: where zero sits, what a negative bar
/// is coloured, and the axis line. Modern Excel keeps these in the sheet's
/// extension block beside a compatibility rule, which is what ties the two
/// together.
#[derive(Clone, Default)]
pub struct X14Settings {
    /// Absent in the file means automatic, which is the schema default.
    pub axis: Option<Axis>,
    pub negative_same_as_positive: bool,
    pub negative_color: Option<String>,
    pub axis_color: Option<String>,
}

/// The extension block's data bars, in file order, each with the GUID a base
/// rule names.
pub fn x14_bars(xml: &str, palette: Palette) -> Vec<(String, X14Settings)> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut out = Vec::new();
    let mut inside = false;
    let mut id: Option<String> = None;
    let mut is_bar = false;
    let mut settings = X14Settings::default();

    loop {
        buf.clear();
        let event = reader.read_event_into(&mut buf);
        match event {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => match element.local_name().as_ref() {
                b"conditionalFormattings" => inside = true,
                b"conditionalFormatting" if inside => {
                    id = None;
                    is_bar = false;
                    settings = X14Settings::default();
                }
                b"cfRule" if inside => {
                    id = attr(&element, b"id");
                    is_bar = attr(&element, b"type").as_deref() == Some("dataBar");
                }
                b"dataBar" if inside && is_bar => {
                    settings.axis = Some(match attr(&element, b"axisPosition").as_deref() {
                        Some("none") => Axis::None,
                        Some("middle") => Axis::Middle,
                        _ => Axis::Auto,
                    });
                    settings.negative_same_as_positive = flag(attr(&element, b"negativeBarColorSameAsPositive"));
                }
                b"negativeFillColor" if inside && is_bar => {
                    settings.negative_color = color_of(&element, palette);
                }
                b"axisColor" if inside && is_bar => {
                    settings.axis_color = color_of(&element, palette);
                }
                _ => {}
            },
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"conditionalFormatting" if inside => {
                    if is_bar {
                        if let Some(id) = id.take() {
                            out.push((id, std::mem::take(&mut settings)));
                        }
                    }
                }
                b"conditionalFormattings" => inside = false,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

/// Ties the extension block's settings to the base rules that name them.
///
/// A bar written only in the extension — no compatibility rule beside it — is
/// left alone, because Excel leaves it alone: a hand-edited file whose base
/// rules were removed exports a picture with no bars at all. The extension is
/// an addition to a rule, not a rule of its own.
pub fn attach_x14(rules: &mut [Rule], xml: &str, palette: Palette) {
    let bars = x14_bars(xml, palette);
    if bars.is_empty() {
        return;
    }
    for rule in rules.iter_mut() {
        let Some(id) = rule.x14_id.as_ref() else {
            continue;
        };
        let Some((_, settings)) = bars.iter().find(|(bar_id, _)| bar_id == id) else {
            continue;
        };
        if let Paint::DataBar(bar) = &mut rule.paint {
            bar.axis = settings.axis.unwrap_or(Axis::None);
            bar.axis_color = settings.axis_color.clone();
            if !settings.negative_same_as_positive {
                bar.negative_color = settings.negative_color.clone();
            }
        }
    }
}

/// Reads the workbook's `<dxfs>`.
pub fn dxfs(xml: &str, palette: Palette) -> Vec<Patch> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut out = Vec::new();

    let mut in_dxfs = false;
    let mut patch: Option<Patch> = None;
    let mut part = Part::None;
    let mut edge: Option<Side> = None;
    let mut pattern_type: Option<String> = None;
    let mut fg: Option<String> = None;
    let mut bg: Option<String> = None;

    let finish =
        |patch: Option<Patch>, pattern_type: Option<String>, fg: Option<String>, bg: Option<String>| -> Option<Patch> {
            patch.map(|mut patch| {
                patch.fill = dxf_fill(pattern_type.as_deref(), fg, bg);
                patch
            })
        };

    loop {
        buf.clear();
        let event = reader.read_event_into(&mut buf);
        let empty = matches!(event, Ok(Event::Empty(_)));
        match event {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"dxfs" if !empty => in_dxfs = true,
                    b"dxf" if in_dxfs => {
                        if empty {
                            out.push(Patch::default());
                        } else {
                            patch = Some(Patch::default());
                            part = Part::None;
                            edge = None;
                            pattern_type = None;
                            fg = None;
                            bg = None;
                        }
                    }
                    b"font" if patch.is_some() && !empty => part = Part::Font,
                    b"fill" if patch.is_some() && !empty => part = Part::Fill,
                    b"border" if patch.is_some() && !empty => {
                        part = Part::Border;
                        edge = None;
                        if let Some(patch) = patch.as_mut() {
                            patch.border = Some(CellBorder::default());
                        }
                    }
                    b"left" | b"right" | b"top" | b"bottom" if part == Part::Border => {
                        let border = patch.as_mut().and_then(|patch| patch.border.as_mut());
                        edge = set_edge(&element, border, element.local_name().as_ref());
                    }
                    // `<color>` means the font's colour in one part of a `dxf`
                    // and one side's in another, so which part this is decides
                    // where it lands.
                    b"color" if part == Part::Border => {
                        let border = patch.as_mut().and_then(|patch| patch.border.as_mut());
                        color_edge(&element, border, edge, palette);
                    }
                    b"color" if part == Part::Font => {
                        if let Some(patch) = patch.as_mut() {
                            patch.color = color_of(&element, palette);
                        }
                    }
                    b"b" if part == Part::Font => {
                        if let Some(patch) = patch.as_mut() {
                            let off = matches!(attr(&element, b"val").as_deref(), Some("0" | "false"));
                            patch.bold = Some(!off);
                        }
                    }
                    b"patternFill" if part == Part::Fill => {
                        pattern_type = attr(&element, b"patternType");
                    }
                    b"fgColor" if part == Part::Fill => fg = color_of(&element, palette),
                    b"bgColor" if part == Part::Fill => bg = color_of(&element, palette),
                    _ => {}
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"dxfs" => in_dxfs = false,
                b"dxf" if in_dxfs => {
                    if let Some(done) = finish(patch.take(), pattern_type.take(), fg.take(), bg.take()) {
                        out.push(done);
                    }
                }
                b"font" | b"fill" | b"border" => part = Part::None,
                b"left" | b"right" | b"top" | b"bottom" if part == Part::Border => edge = None,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    for patch in out.iter_mut() {
        if patch.border.as_ref().is_some_and(no_edges) {
            patch.border = None;
        }
    }
    out
}

/// Which part of a `<dxf>` the parser is inside.
#[derive(Clone, Copy, PartialEq)]
pub enum Part {
    None,
    Font,
    Fill,
    Border,
}

pub fn no_edges(border: &CellBorder) -> bool {
    border.top.is_none() && border.right.is_none() && border.bottom.is_none() && border.left.is_none()
}

/// A differential fill names its colour in `bgColor` and usually leaves the
/// pattern type out altogether — Excel paints that solid, which is the shape
/// behind every "light red fill" conditional format. An explicit `none` paints
/// nothing, and any of the hatched patterns has no flat colour to show.
pub fn dxf_fill(pattern_type: Option<&str>, fg: Option<String>, bg: Option<String>) -> Option<String> {
    match pattern_type.filter(|kind| !kind.is_empty()) {
        Some("none") => None,
        Some("solid") => fg.or(bg),
        Some(_) => None,
        None => bg.or(fg),
    }
}
