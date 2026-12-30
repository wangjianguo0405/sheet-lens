use super::*;

/// Reads one sheet's drawing part into shapes.
pub fn parse(
    xml: &str,
    grid: &Grid,
    theme: &[Option<String>],
    ln_widths: &[f64],
    fonts: &HashMap<String, String>,
    fill_styles: &[ThemeFill],
) -> Vec<Shape> {
    Parser::new(grid, theme, ln_widths, fonts, fill_styles).run(xml)
}

/// An anchor corner as the file writes it: a cell plus an EMU offset into it.
#[derive(Clone, Copy, Default)]
pub struct Point {
    pub col: u32,
    pub col_off: f64,
    pub row: u32,
    pub row_off: f64,
}

#[derive(Clone, Copy, PartialEq)]
pub enum AnchorKind {
    TwoCell,
    OneCell,
    Absolute,
}

/// Whether the file said nothing about a fill (`None`) or said "no fill"
/// (`Some(None)`), which is not the same thing when a style ref could supply one.
pub type ExplicitFill = Option<Option<Fill>>;

#[derive(Default)]
pub struct LineSpec {
    /// True once `<a:ln>` was seen at all, even with nothing inside it.
    pub declared: bool,
    pub none: bool,
    pub color: Option<Fill>,
    pub width: Option<f64>,
    pub dash: Option<String>,
    pub head: Option<Arrow>,
    pub tail: Option<Arrow>,
    pub join: Option<String>,
    pub miter: Option<f64>,
}

/// The `xdr:style` refs, which colour a shape that declares no colours itself.
#[derive(Default)]
pub struct StyleRefs {
    pub ln: Option<(u32, Fill)>,
    pub fill: Option<(u32, Fill)>,
    pub font: Option<Fill>,
}

/// A corner of an anchor's box: column, offset into that column in px, row and
/// offset into that row in px.
pub type BoxCorner = (u32, f64, u32, f64);

/// An anchor's box as its two corners: top-left and bottom-right.
pub type AnchorBox = (BoxCorner, BoxCorner);

/// Where a group's children live. A group carries a child coordinate space
/// (`chOff`/`chExt`) that maps onto the group's own box, and Excel places that
/// box from the anchor — its `xfrm` is a cached copy that a resized sheet can
/// leave stale. The frame is the group's rect as a fraction of the anchor, which
/// is what lets the renderer resolve children against its own column widths
/// instead of the parser's approximate ones. Nested groups compose.
pub struct GroupXform {
    pub ch_off: (f64, f64),
    pub ch_ext: (f64, f64),
    /// `[left, top, width, height]` as fractions of the anchor's box.
    pub frame: [f64; 4],
    /// The innermost enclosing anchor, whose box the fractions are against.
    pub anchor: AnchorBox,
    /// The anchor's own fixed size when it is a sized anchor: the box's width
    /// and height in pixels, whatever the columns under it measure.
    pub anchor_size: Option<(f64, f64)>,
    /// The group's own fill, which a child with `<a:grpFill/>` draws with.
    pub fill: Option<Fill>,
}

impl GroupXform {
    /// A child group's rect as fractions of the same anchor box this group's
    /// frame is measured in.
    pub fn child_frame(&self, off: (f64, f64), ext: (f64, f64)) -> [f64; 4] {
        let sx = if self.ch_ext.0 != 0.0 { 1.0 / self.ch_ext.0 } else { 0.0 };
        let sy = if self.ch_ext.1 != 0.0 { 1.0 / self.ch_ext.1 } else { 0.0 };
        [
            self.frame[0] + (off.0 - self.ch_off.0) * sx * self.frame[2],
            self.frame[1] + (off.1 - self.ch_off.1) * sy * self.frame[3],
            ext.0 * sx * self.frame[2],
            ext.1 * sy * self.frame[3],
        ]
    }
}

/// A shape's place inside its group, as a fraction of the group's anchor box.
#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct GroupFrame {
    pub from_col: u32,
    pub from_x: f64,
    pub from_row: u32,
    pub from_y: f64,
    pub to_col: u32,
    pub to_x: f64,
    pub to_row: u32,
    pub to_y: f64,
    /// The group's box when its anchor states the size outright, in pixels.
    /// Without it the renderer measures the box from the cells, which ties a
    /// sized anchor to the parser's approximate column widths.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub anchor_size: Option<(f64, f64)>,
    pub fx: f64,
    pub fy: f64,
    pub fw: f64,
    pub fh: f64,
}

/// Which slot the colour element now being read will fill.
#[derive(Clone, Copy, PartialEq)]
pub enum Target {
    Fill,
    Line,
    Run,
    LnRef,
    FillRef,
    FontRef,
    /// A `<a:gs>` stop inside a gradient, which is being collected rather than
    /// committed straight to the shape.
    GradientStop,
    /// `<a:effectRef>` carries a colour too, but it tints a shadow we do not
    /// draw. It needs a target of its own so it cannot be mistaken for a fill.
    EffectRef,
    /// The hatch and ground colours inside a `<a:pattFill>`.
    PatternFg,
    PatternBg,
}

pub struct Parser<'a> {
    pub grid: &'a Grid,
    pub theme: &'a [Option<String>],
    pub ln_widths: &'a [f64],
    pub out: Vec<Shape>,
    /// The element names currently open, so a leaf can ask what encloses it.
    pub stack: Vec<Vec<u8>>,
    pub anchor: Option<AnchorKind>,
    pub from: Point,
    pub to: Option<Point>,
    pub size: (f64, f64),
    pub pos: (f64, f64),
    pub current: Option<Shape>,
    /// The custom geometry being read, until its `custGeom` closes.
    pub custom: Option<CustomGeometry>,
    pub fill: ExplicitFill,
    pub line: LineSpec,
    pub refs: StyleRefs,
    /// The colour element being read, committed when it closes.
    pub pending: Option<(Fill, Target)>,
    /// The `idx` of the style ref now open, which selects its colour variant.
    pub ref_slot: Option<Target>,
    pub ref_index: u32,
    /// The gradient being collected, as its stops and its direction.
    pub gradient: Option<(Vec<Stop>, f64)>,
    /// The `<a:path>` of the gradient being collected, when it has one.
    pub gradient_path: Option<RadialPath>,
    /// The `<a:pattFill>` being collected, from its start to its end.
    pub pattern: Option<PatternFill>,
    pub paras: Vec<Vec<Run>>,
    /// One base-direction flag per paragraph, parallel to `paras`.
    pub para_rtl: Vec<bool>,
    /// The direction `lstStyle` gives a paragraph that names none.
    pub list_style_rtl: Option<bool>,
    /// The `lnSpc` of each paragraph, parallel to `paras`.
    pub para_line: Vec<Option<LineSpacing>>,
    /// The line spacing `lstStyle` gives a paragraph that names none.
    pub list_style_line: Option<LineSpacing>,
    pub run: Option<Run>,
    pub text_size: Option<f64>,
    /// One alignment per paragraph, parallel to `paras`.
    pub para_align: Vec<String>,
    /// The alignment `lstStyle` gives a paragraph that names none.
    pub list_style_align: Option<String>,
    pub text_valign: Option<String>,
    pub text_wrap: Option<bool>,
    pub text_vert: Option<String>,
    pub text_insets: Option<[f64; 4]>,
    pub text_color: Option<Fill>,
    /// The paragraph's own `b`/`i`, which a run that does not name them
    /// inherits. A shape's `lstStyle` is only the outermost default.
    pub text_bold: Option<bool>,
    pub text_italic: Option<bool>,
    /// The face the shape's own `defRPr` names, which its runs inherit.
    pub text_family: Option<String>,
    /// That face's classification, for runs that name none of their own.
    pub text_panose: Option<String>,
    pub text_charset: Option<i32>,
    pub text_pitch: Option<u32>,
    /// The east asian and complex-script faces the shape's own run properties
    /// name, which its runs inherit.
    pub text_ea: Option<String>,
    pub text_cs: Option<String>,
    /// The theme's own font scheme, which `+mn-ea` and its like index into.
    pub theme_fonts: &'a HashMap<String, String>,
    /// The theme's `fillStyleLst`, which a shape's `fillRef idx` counts into.
    pub fill_styles: &'a [ThemeFill],
    /// The group transforms now open, innermost last. A shape inside one is
    /// placed by its own `xfrm` — the anchor belongs to the group.
    pub groups: Vec<GroupXform>,
    /// A group's `xfrm`, in EMU, collected between its start and its end.
    pub group_off: (f64, f64),
    pub group_ext: (f64, f64),
    pub group_ch_off: (f64, f64),
    pub group_ch_ext: (f64, f64),
    /// The shape's own `xfrm` offset and size, in EMU. Unused unless the shape
    /// sits in a group; otherwise its anchor is what places it.
    pub sp_off: (f64, f64),
    pub sp_ext: (f64, f64),
    /// The fill the group being read declares (`grpSpPr`), for children that
    /// say `<a:grpFill/>`.
    pub group_fill: ExplicitFill,
    /// Whether the shape being read asked for its group's fill.
    pub shape_group_fill: bool,
}

impl<'a> Parser<'a> {
    fn new(
        grid: &'a Grid,
        theme: &'a [Option<String>],
        ln_widths: &'a [f64],
        fonts: &'a HashMap<String, String>,
        fill_styles: &'a [ThemeFill],
    ) -> Self {
        Self {
            grid,
            theme,
            ln_widths,
            theme_fonts: fonts,
            fill_styles,
            out: Vec::new(),
            stack: Vec::new(),
            anchor: None,
            from: Point::default(),
            to: None,
            size: (0.0, 0.0),
            pos: (0.0, 0.0),
            current: None,
            custom: None,
            fill: None,
            line: LineSpec::default(),
            refs: StyleRefs::default(),
            pending: None,
            ref_slot: None,
            ref_index: 0,
            gradient: None,
            gradient_path: None,
            pattern: None,
            paras: Vec::new(),
            para_rtl: Vec::new(),
            list_style_rtl: None,
            para_line: Vec::new(),
            list_style_line: None,
            run: None,
            text_size: None,
            para_align: Vec::new(),
            list_style_align: None,
            text_valign: None,
            text_wrap: None,
            text_vert: None,
            text_insets: None,
            text_color: None,
            text_bold: None,
            text_italic: None,
            text_family: None,
            text_panose: None,
            text_charset: None,
            text_pitch: None,
            text_ea: None,
            text_cs: None,
            groups: Vec::new(),
            group_off: (0.0, 0.0),
            group_ext: (0.0, 0.0),
            group_ch_off: (0.0, 0.0),
            group_ch_ext: (0.0, 0.0),
            sp_off: (0.0, 0.0),
            sp_ext: (0.0, 0.0),
            group_fill: None,
            shape_group_fill: false,
        }
    }

    /// Opens a command on the custom path being read.
    fn custom_command(&mut self, kind: &[u8]) -> Option<&mut CustomCommand> {
        let path = self.custom.as_mut()?.paths.last_mut()?;
        path.commands.push(CustomCommand {
            kind: String::from_utf8_lossy(kind).into_owned(),
            points: Vec::new(),
            arc: None,
        });
        path.commands.last_mut()
    }

    /// The local name of the element enclosing the one being read.
    fn parent(&self) -> &[u8] {
        self.stack.last().map(Vec::as_slice).unwrap_or(b"")
    }

    /// Whether the `xfrm` being read is a group's rather than a shape's.
    fn in_group_xfrm(&self) -> bool {
        self.stack.iter().rev().nth(1).map(Vec::as_slice) == Some(b"grpSpPr")
    }

    /// Whether the `xfrm` being read belongs to the shape's own geometry, as
    /// opposed to a group's or a text body's.
    fn in_shape_xfrm(&self) -> bool {
        self.stack.iter().rev().nth(1).map(Vec::as_slice) == Some(b"spPr")
    }

    /// Records an `lnSpc` value on the paragraph open, or as `lstStyle`'s
    /// default for paragraphs that name none.
    fn set_line_spacing(&mut self, spacing: LineSpacing) {
        if self.in_list_style() {
            self.list_style_line = Some(spacing);
        } else if let Some(slot) = self.para_line.last_mut() {
            *slot = Some(spacing);
        }
    }

    /// Whether the element being read sits in the shape's `lstStyle`, whose
    /// defaults are overridden by a paragraph's or a run's own formatting.
    fn in_list_style(&self) -> bool {
        self.stack.iter().any(|name| name == b"lstStyle")
    }

    /// Whether the element being read is a group's own properties — its fill,
    /// as opposed to a child's.
    fn in_group_props(&self) -> bool {
        self.stack.iter().any(|name| name == b"grpSpPr")
    }

    /// The face a `typeface` names, which may be a slot in the theme's font
    /// scheme rather than a font: `+mn-lt` is the minor scheme's latin face and
    /// `+mj-ea` the major scheme's east asian one. A slot the theme leaves
    /// empty has no face, and the run then draws in what it inherits.
    fn font_name(&self, typeface: Option<String>) -> Option<String> {
        let name = typeface?;
        let Some(slot) = name.strip_prefix('+') else {
            return Some(name);
        };
        self.theme_fonts.get(slot).cloned()
    }

    fn run(mut self, xml: &str) -> Vec<Shape> {
        let mut reader = XmlReader::from_str(xml);
        let mut buf = Vec::new();

        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(element)) => {
                    let name = element.local_name().as_ref().to_vec();
                    self.start(&element, &name);
                    self.stack.push(name);
                }
                Ok(Event::Empty(element)) => {
                    let name = element.local_name().as_ref().to_vec();
                    self.start(&element, &name);
                    // A self-closing colour element never gets an end event, and
                    // most colours in a drawing — every plain `<a:srgbClr/>` — are
                    // written that way.
                    self.flush(&name);
                }
                Ok(Event::Text(text)) => {
                    if let Ok(content) = text.xml_content(XmlVersion::default()) {
                        self.text(&content);
                    }
                }
                // An entity is its own event rather than part of the text beside
                // it, so `&lt;` in a shape's wording is stitched back in here.
                Ok(Event::GeneralRef(reference)) => {
                    if let Some(ch) = crate::layout::entity_text(&reference) {
                        self.text(&ch.to_string());
                    }
                }
                Ok(Event::End(element)) => {
                    let name = element.local_name().as_ref().to_vec();
                    self.end(&name);
                    if self.stack.last().map(Vec::as_slice) == Some(name.as_slice()) {
                        self.stack.pop();
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
        self.out
    }

    /// `a:col`, `a:colOff`, `a:row`, `a:rowOff` and `a:t` all put their value in
    /// the element's own text; nothing else in a drawing carries any.
    fn text(&mut self, content: &str) {
        match self.parent() {
            b"col" => {
                let value = content.trim().parse::<u32>().unwrap_or(0);
                self.corner().col = value;
            }
            b"colOff" => {
                let value = content.trim().parse::<f64>().unwrap_or(0.0);
                self.corner().col_off = value;
            }
            b"row" => {
                let value = content.trim().parse::<u32>().unwrap_or(0);
                self.corner().row = value;
            }
            b"rowOff" => {
                let value = content.trim().parse::<f64>().unwrap_or(0.0);
                self.corner().row_off = value;
            }
            b"t" => {
                if let Some(run) = self.run.as_mut() {
                    run.text.push_str(content);
                }
            }
            _ => {}
        }
    }

    /// The corner the enclosing element belongs to.
    fn corner(&mut self) -> &mut Point {
        match self.stack.get(self.stack.len().wrapping_sub(2)).map(Vec::as_slice) {
            Some(b"to") => self.to.get_or_insert_with(Point::default),
            _ => &mut self.from,
        }
    }

    fn start(&mut self, element: &BytesStart, name: &[u8]) {
        // A paragraph mark is not drawn: `endParaRPr` styles the invisible
        // character that ends a paragraph, and everything it carries —
        // a `solidFill` most of all — says nothing about the shape or its
        // text. Read as a fill it painted the whole box black under black
        // text, which is how a shape with no fill at all came out as a
        // black rectangle (2026-11-13).
        if self.stack.iter().any(|name| name == b"endParaRPr") {
            return;
        }
        let parent = self.parent().to_vec();
        match name {
            b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor" => {
                self.anchor = Some(match name {
                    b"twoCellAnchor" => AnchorKind::TwoCell,
                    b"oneCellAnchor" => AnchorKind::OneCell,
                    _ => AnchorKind::Absolute,
                });
                self.from = Point::default();
                self.to = None;
                self.size = (0.0, 0.0);
                self.pos = (0.0, 0.0);
                self.groups.clear();
            }
            b"to" => self.to = Some(Point::default()),
            // Only the anchor's own `ext` sizes the shape; the one inside `xfrm`
            // is a cached copy of a box we work out from the anchor anyway.
            b"ext" if parent == b"oneCellAnchor" || parent == b"absoluteAnchor" => {
                self.size = (
                    emu_to_px(num_attr(element, b"cx").unwrap_or(0.0)),
                    emu_to_px(num_attr(element, b"cy").unwrap_or(0.0)),
                );
            }
            b"pos" if parent == b"absoluteAnchor" => {
                self.pos = (
                    emu_to_px(num_attr(element, b"x").unwrap_or(0.0)),
                    emu_to_px(num_attr(element, b"y").unwrap_or(0.0)),
                );
            }
            b"sp" | b"cxnSp" | b"pic" | b"graphicFrame" => {
                self.current = Some(Shape {
                    kind: match name {
                        b"pic" => "picture".to_owned(),
                        b"graphicFrame" => "frame".to_owned(),
                        _ => String::new(),
                    },
                    ..Shape::default()
                });
                self.custom = None;
                self.fill = None;
                self.line = LineSpec::default();
                self.refs = StyleRefs::default();
                self.paras.clear();
                self.para_rtl.clear();
                self.list_style_rtl = None;
                self.para_line.clear();
                self.list_style_line = None;
                self.run = None;
                self.text_size = None;
                self.para_align.clear();
                self.list_style_align = None;
                self.text_valign = None;
                self.text_wrap = None;
                self.text_vert = None;
                self.text_insets = None;
                self.text_color = None;
                self.text_bold = None;
                self.text_italic = None;
                self.text_family = None;
                self.text_panose = None;
                self.text_charset = None;
                self.text_pitch = None;
                self.text_ea = None;
                self.text_cs = None;
                self.sp_off = (0.0, 0.0);
                self.sp_ext = (0.0, 0.0);
                self.shape_group_fill = false;
            }
            b"xfrm" if parent == b"spPr" || parent == b"txXfrm" => {
                if let Some(shape) = self.current.as_mut() {
                    shape.rot = num_attr(element, b"rot").unwrap_or(0.0) / 60_000.0;
                    shape.flip_h = is_true(element, b"flipH");
                    shape.flip_v = is_true(element, b"flipV");
                }
            }
            // A group's `xfrm` maps its children's coordinate space onto its own.
            b"grpSp" => self.group_fill = None,
            b"xfrm" if parent == b"grpSpPr" => {
                self.group_off = (0.0, 0.0);
                self.group_ext = (0.0, 0.0);
                self.group_ch_off = (0.0, 0.0);
                self.group_ch_ext = (0.0, 0.0);
            }
            b"off" if parent == b"xfrm" => {
                let at = (
                    num_attr(element, b"x").unwrap_or(0.0),
                    num_attr(element, b"y").unwrap_or(0.0),
                );
                if self.in_group_xfrm() {
                    self.group_off = at;
                } else if self.in_shape_xfrm() {
                    self.sp_off = at;
                }
            }
            b"ext" if parent == b"xfrm" => {
                let size = (
                    num_attr(element, b"cx").unwrap_or(0.0),
                    num_attr(element, b"cy").unwrap_or(0.0),
                );
                if self.in_group_xfrm() {
                    self.group_ext = size;
                } else if self.in_shape_xfrm() {
                    self.sp_ext = size;
                }
            }
            b"chOff" => {
                self.group_ch_off = (
                    num_attr(element, b"x").unwrap_or(0.0),
                    num_attr(element, b"y").unwrap_or(0.0),
                );
            }
            b"chExt" => {
                self.group_ch_ext = (
                    num_attr(element, b"cx").unwrap_or(0.0),
                    num_attr(element, b"cy").unwrap_or(0.0),
                );
            }
            b"prstGeom" => {
                if let Some(shape) = self.current.as_mut()
                    && shape.kind.is_empty()
                {
                    shape.kind = attr(element, b"prst").unwrap_or_else(|| "rect".to_owned());
                }
            }
            b"custGeom" => self.custom = Some(CustomGeometry::default()),
            // The guide list belongs to a custom geometry; `avLst` has `gd`s of
            // its own, which are read as preset adjustments below.
            b"gd" if parent == b"gdLst" => {
                if let Some(custom) = self.custom.as_mut() {
                    custom.guides.push(CustomGuide {
                        name: attr(element, b"name").unwrap_or_default(),
                        formula: attr(element, b"fmla").unwrap_or_default(),
                    });
                }
            }
            // `<a:path>` inside a gradient names the contour its stops follow.
            b"path" if self.gradient.is_some() => {
                self.gradient_path = Some(RadialPath {
                    kind: attr(element, b"path").unwrap_or_default(),
                    focus: [0.0; 4],
                });
            }
            b"fillToRect" if self.gradient_path.is_some() => {
                if let Some(radial) = self.gradient_path.as_mut() {
                    let inset = |name: &[u8]| num_attr(element, name).unwrap_or(0.0) / 100_000.0;
                    radial.focus = [inset(b"l"), inset(b"t"), inset(b"r"), inset(b"b")];
                }
            }
            b"path" if parent == b"pathLst" => {
                if let Some(custom) = self.custom.as_mut() {
                    custom.paths.push(CustomPath {
                        w: num_attr(element, b"w").unwrap_or(0.0),
                        h: num_attr(element, b"h").unwrap_or(0.0),
                        fill: attr(element, b"fill"),
                        stroke: attr(element, b"stroke").map(|value| value == "1" || value == "true"),
                        commands: Vec::new(),
                    });
                }
            }
            b"moveTo" | b"lnTo" | b"cubicBezTo" | b"quadBezTo" | b"close" if parent == b"path" => {
                self.custom_command(name);
            }
            b"arcTo" if parent == b"path" => {
                let arc = [
                    attr(element, b"wR").unwrap_or_default(),
                    attr(element, b"hR").unwrap_or_default(),
                    attr(element, b"stAng").unwrap_or_default(),
                    attr(element, b"swAng").unwrap_or_default(),
                ];
                if let Some(command) = self.custom_command(name) {
                    command.arc = Some(arc);
                }
            }
            b"pt" if matches!(parent.as_slice(), b"moveTo" | b"lnTo" | b"cubicBezTo" | b"quadBezTo") => {
                let point = [
                    attr(element, b"x").unwrap_or_else(|| "0".to_owned()),
                    attr(element, b"y").unwrap_or_else(|| "0".to_owned()),
                ];
                if let Some(command) = self
                    .custom
                    .as_mut()
                    .and_then(|custom| custom.paths.last_mut())
                    .and_then(|path| path.commands.last_mut())
                {
                    command.points.push(point);
                }
            }
            // `fmla="val 18750"` is thousandths of a percent of the shape size.
            b"gd" if parent == b"avLst" => {
                let value = attr(element, b"fmla")
                    .and_then(|formula| formula.strip_prefix("val ").map(str::to_owned))
                    .and_then(|value| value.trim().parse::<f64>().ok());
                if let (Some(shape), Some(value)) = (self.current.as_mut(), value) {
                    shape.adjust.push(value);
                }
            }
            b"noFill" => {
                if parent == b"ln" {
                    self.line.none = true;
                } else if self.in_group_props() {
                    self.group_fill = Some(None);
                } else if self.fill.is_none() {
                    self.fill = Some(None);
                }
            }
            // `<a:grpFill/>` is the child taking its group's own fill.
            b"grpFill" => self.shape_group_fill = true,
            // A pattern fill: `prst` names one of DrawingML's 54 hatches, and
            // the two colour containers that follow say which ink and ground.
            b"pattFill" if self.parent_is_sp_pr(&parent) && self.fill.is_none() => {
                self.pattern = Some(PatternFill {
                    kind: attr(element, b"prst").unwrap_or_default(),
                    fg: None,
                    bg: None,
                });
            }
            b"gradFill" if self.parent_is_sp_pr(&parent) => {
                self.gradient = Some((Vec::new(), 0.0));
                self.gradient_path = None;
            }
            b"gs" => {
                if let Some((stops, _)) = self.gradient.as_mut() {
                    stops.push(Stop {
                        pos: num_attr(element, b"pos").unwrap_or(0.0) / 100_000.0,
                        ..Stop::default()
                    });
                }
            }
            b"lin" => {
                if let Some((_, angle)) = self.gradient.as_mut() {
                    // 60000ths of a degree, clockwise, zero pointing right.
                    *angle = num_attr(element, b"ang").unwrap_or(0.0) / 60_000.0;
                }
            }
            b"ln" => {
                self.line.declared = true;
                if let Some(width) = num_attr(element, b"w") {
                    self.line.width = Some(emu_to_px(width));
                }
            }
            b"prstDash" if parent == b"ln" => self.line.dash = attr(element, b"val"),
            b"headEnd" if parent == b"ln" => self.line.head = read_arrow(element),
            b"tailEnd" if parent == b"ln" => self.line.tail = read_arrow(element),
            // Join styles. `lim` is a percentage, so 800000 is eight times the
            // line width; a join the file does not describe is mitered.
            b"miter" if parent == b"ln" => {
                self.line.join = Some("miter".to_owned());
                if let Some(limit) = num_attr(element, b"lim") {
                    self.line.miter = Some(limit / 100_000.0);
                }
            }
            b"round" if parent == b"ln" => self.line.join = Some("round".to_owned()),
            b"bevel" if parent == b"ln" => self.line.join = Some("bevel".to_owned()),
            b"lnRef" | b"fillRef" | b"fontRef" | b"effectRef" => {
                self.ref_slot = Some(match name {
                    b"lnRef" => Target::LnRef,
                    b"fillRef" => Target::FillRef,
                    b"fontRef" => Target::FontRef,
                    _ => Target::EffectRef,
                });
                self.ref_index = num_attr(element, b"idx").unwrap_or(0.0) as u32;
            }
            b"srgbClr" => {
                self.pending = attr(element, b"val")
                    .and_then(|hex| parse_hex(&hex))
                    .map(|color| (Fill::solid(color, 1.0), self.target()));
            }
            b"schemeClr" => {
                self.pending = attr(element, b"val")
                    .and_then(|name| scheme_slot(&name))
                    .and_then(|index| self.theme.get(index as usize).cloned().flatten())
                    .map(|color| (Fill::solid(color, 1.0), self.target()));
            }
            b"sysClr" => {
                self.pending = attr(element, b"lastClr")
                    .and_then(|hex| parse_hex(&hex))
                    .map(|color| (Fill::solid(color, 1.0), self.target()));
            }
            b"shade" | b"tint" | b"lumMod" | b"lumOff" | b"satMod" | b"satOff" | b"alpha" => {
                if let Some(percent) = num_attr(element, b"val") {
                    self.modify(name, percent / 100_000.0);
                }
            }
            b"bodyPr" => {
                self.text_valign = Some(
                    match attr(element, b"anchor").as_deref() {
                        Some("ctr") => "middle",
                        Some("b") => "bottom",
                        _ => "top",
                    }
                    .to_owned(),
                );
                self.text_wrap = Some(attr(element, b"wrap").as_deref() != Some("none"));
                // `horz` is the default spelled out, and Excel writes it on
                // every plain text box; only a real direction is kept.
                self.text_vert = attr(element, b"vert").filter(|value| value != "horz");
                let inset =
                    |name: &[u8], index: usize| emu_to_px(num_attr(element, name).unwrap_or(DEFAULT_INSETS_EMU[index]));
                self.text_insets = Some([
                    inset(b"lIns", 0),
                    inset(b"tIns", 1),
                    inset(b"rIns", 2),
                    inset(b"bIns", 3),
                ]);
            }
            b"p" => {
                self.paras.push(Vec::new());
                self.para_rtl.push(self.list_style_rtl.unwrap_or(false));
                self.para_line.push(None);
                self.para_align
                    .push(self.list_style_align.clone().unwrap_or_else(|| "left".to_owned()));
            }
            // `spcPct` and `spcPts` also spell a paragraph's space before and
            // after; only the line-spacing ones sit under `lnSpc`.
            b"spcPct" if parent == b"lnSpc" => {
                if let Some(value) = num_attr(element, b"val") {
                    self.set_line_spacing(LineSpacing::Percent {
                        value: value / 100_000.0,
                    });
                }
            }
            b"spcPts" if parent == b"lnSpc" => {
                if let Some(value) = num_attr(element, b"val") {
                    self.set_line_spacing(LineSpacing::Points { value: value / 100.0 });
                }
            }
            b"pPr" => {
                if let Some(align) = attr(element, b"algn")
                    && let Some(slot) = self.para_align.last_mut()
                {
                    *slot = align_of(&align);
                }
                if let Some(rtl) = bool_attr(element, b"rtl")
                    && let Some(flag) = self.para_rtl.last_mut()
                {
                    *flag = rtl;
                }
            }
            // The level properties in `lstStyle` are the defaults a paragraph
            // that names no direction or alignment of its own takes.
            b"lvl1pPr" if self.in_list_style() => {
                if let Some(rtl) = bool_attr(element, b"rtl") {
                    self.list_style_rtl = Some(rtl);
                }
                if let Some(align) = attr(element, b"algn") {
                    self.list_style_align = Some(align_of(&align));
                }
            }
            b"r" => {
                self.run = Some(Run {
                    bold: self.text_bold.unwrap_or(false),
                    italic: self.text_italic.unwrap_or(false),
                    ..Run::default()
                })
            }
            // An explicit line break inside a paragraph. It is a run of its own
            // so the renderer's `pre-wrap` turns it into the break Excel draws.
            b"br" if parent == b"p" => {
                if let Some(para) = self.paras.last_mut() {
                    para.push(Run {
                        text: "\n".to_owned(),
                        ..Run::default()
                    });
                }
            }
            // A run's own `rPr` is the most specific text formatting; a
            // paragraph's `defRPr` sits under it, and a shape's `lstStyle` is
            // the outermost default — so a real level beats `lstStyle` even
            // when it comes later in the file, while an attribute a run omits
            // is inherited rather than turned off.
            b"rPr" | b"defRPr" => {
                let in_list_style = self.in_list_style();
                match self.run.as_mut() {
                    Some(run) => {
                        if let Some(bold) = bool_attr(element, b"b") {
                            run.bold = bold;
                        }
                        if let Some(italic) = bool_attr(element, b"i") {
                            run.italic = italic;
                        }
                    }
                    None => {
                        if let Some(bold) = bool_attr(element, b"b")
                            && (!in_list_style || self.text_bold.is_none())
                        {
                            self.text_bold = Some(bold);
                        }
                        if let Some(italic) = bool_attr(element, b"i")
                            && (!in_list_style || self.text_italic.is_none())
                        {
                            self.text_italic = Some(italic);
                        }
                    }
                }
                if let Some(size) = num_attr(element, b"sz")
                    && (self.run.is_some() || !in_list_style || self.text_size.is_none())
                {
                    self.text_size = Some(size / 100.0);
                }
            }
            // `<a:latin typeface>` names the run's font. In a `defRPr` there is
            // no run open and it becomes the shape's own face, which is what
            // the runs that name none inherit.
            b"latin" => {
                let face = self.font_name(attr(element, b"typeface"));
                let panose = attr(element, b"panose");
                let charset = num_attr(element, b"charset").map(|value| value as i32);
                let pitch = num_attr(element, b"pitchFamily").map(|value| value.clamp(0.0, 255.0) as u32);
                if let Some(run) = self.run.as_mut() {
                    run.family = face;
                    if panose.is_some() {
                        run.panose = panose;
                    }
                    if charset.is_some() {
                        run.charset = charset;
                    }
                    if pitch.is_some() {
                        run.pitch = pitch;
                    }
                } else {
                    let in_list_style = self.in_list_style();
                    if self.text_family.is_none() || !in_list_style {
                        self.text_family = face;
                    }
                    if panose.is_some() && (self.text_panose.is_none() || !in_list_style) {
                        self.text_panose = panose;
                    }
                    if charset.is_some() && (self.text_charset.is_none() || !in_list_style) {
                        self.text_charset = charset;
                    }
                    if pitch.is_some() && (self.text_pitch.is_none() || !in_list_style) {
                        self.text_pitch = pitch;
                    }
                }
            }
            // The east asian and complex-script faces sit beside the latin one
            // in the same run properties; a browser uses them per character.
            b"ea" | b"cs" => {
                let face = self.font_name(attr(element, b"typeface"));
                let east = name == b"ea";
                if let Some(run) = self.run.as_mut() {
                    if east {
                        run.ea = face;
                    } else {
                        run.cs = face;
                    }
                } else if east {
                    if self.text_ea.is_none() || !self.in_list_style() {
                        self.text_ea = face;
                    }
                } else if self.text_cs.is_none() || !self.in_list_style() {
                    self.text_cs = face;
                }
            }
            b"blip" => {
                if let Some(shape) = self.current.as_mut() {
                    // `r:embed` names the relationship to the image itself.
                    shape.media = attr(element, b"embed");
                }
            }
            // Thousandths of a percent cut off each side of the image; the
            // sides it does not name are not cropped.
            b"srcRect" => {
                if let Some(shape) = self.current.as_mut() {
                    let side = |name: &[u8]| num_attr(element, name).unwrap_or(0.0) / 100_000.0;
                    shape.crop = Some([side(b"l"), side(b"t"), side(b"r"), side(b"b")]);
                }
            }
            _ => {}
        }
    }

    /// Whether a fill element belongs to the shape rather than to its outline or
    /// one of the style refs.
    fn parent_is_sp_pr(&self, parent: &[u8]) -> bool {
        parent == b"spPr" || parent.is_empty()
    }

    fn end(&mut self, name: &[u8]) {
        match name {
            b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor" => self.anchor = None,
            b"srgbClr" | b"schemeClr" | b"sysClr" => {
                if let Some((fill, target)) = self.pending.take() {
                    self.commit(target, fill);
                }
            }
            b"lnRef" | b"fillRef" | b"fontRef" | b"effectRef" => self.ref_slot = None,
            b"pattFill" => self.finish_pattern(),
            b"gradFill" => {
                // A gradient is a fill in its own right; one that ends with no
                // stops is a fill that was never given any, so it stays absent.
                let radial = self.gradient_path.take();
                self.fill = match self.gradient.take() {
                    Some((stops, angle)) if !stops.is_empty() => Some(Some(Fill {
                        color: stops[0].color.clone(),
                        alpha: stops[0].alpha,
                        stops,
                        angle,
                        pattern: None,
                        radial,
                    })),
                    Some(_) => Some(None),
                    None => self.fill.take(),
                };
            }
            b"r" => {
                if let Some(run) = self.run.take()
                    && let Some(para) = self.paras.last_mut()
                    && !run.text.is_empty()
                {
                    para.push(run);
                }
            }
            // A group's transform and fill are both known once its `grpSpPr`
            // has closed. Its box is the anchor's — Excel draws it from there
            // even when the `xfrm` disagrees — and the children map into it
            // from `chOff`/`chExt`.
            b"grpSpPr" => self.push_group(),
            b"grpSp" => {
                self.groups.pop();
            }
            b"sp" | b"cxnSp" | b"pic" | b"graphicFrame" => self.finish(),
            b"custGeom" => {
                if let Some(shape) = self.current.as_mut()
                    && let Some(custom) = self.custom.take()
                {
                    if shape.kind.is_empty() {
                        shape.kind = "custom".to_owned();
                    }
                    shape.custom = Some(custom);
                }
            }
            _ => {}
        }
    }

    /// Settles an element that closed on itself and so never reported an end.
    fn flush(&mut self, name: &[u8]) {
        match name {
            b"srgbClr" | b"schemeClr" | b"sysClr" => {
                if let Some((fill, target)) = self.pending.take() {
                    self.commit(target, fill);
                }
            }
            b"lnRef" | b"fillRef" | b"fontRef" | b"effectRef" => self.ref_slot = None,
            b"pattFill" => self.finish_pattern(),
            b"grpSpPr" => self.push_group(),
            _ => {}
        }
    }

    /// Turns the `<a:pattFill>` just read into the shape's fill. A pattern with
    /// no `prst` says nothing, and one that arrives after a fill has already
    /// been chosen loses to it, as Excel's own precedence does.
    fn finish_pattern(&mut self) {
        let Some(pattern) = self.pattern.take() else {
            return;
        };
        if pattern.kind.is_empty() || self.fill.is_some() {
            return;
        }
        self.fill = Some(Some(Fill {
            color: pattern.bg.clone().unwrap_or_else(|| "#FFFFFF".to_owned()),
            alpha: 1.0,
            stops: Vec::new(),
            angle: 0.0,
            pattern: Some(pattern),
            radial: None,
        }));
    }

    /// Opens the transform and fill a group puts its children in, once its
    /// `grpSpPr` has been read.
    fn push_group(&mut self) {
        let (frame, anchor, anchor_size) = match self.groups.last() {
            Some(parent) => (
                parent.child_frame(self.group_off, self.group_ext),
                parent.anchor,
                parent.anchor_size,
            ),
            None => {
                let sized = matches!(self.anchor, Some(AnchorKind::OneCell | AnchorKind::Absolute))
                    && self.size.0 > 0.0
                    && self.size.1 > 0.0;
                ([0.0, 0.0, 1.0, 1.0], self.resolve_box(), sized.then_some(self.size))
            }
        };
        self.groups.push(GroupXform {
            ch_off: self.group_ch_off,
            ch_ext: self.group_ch_ext,
            frame,
            anchor,
            anchor_size,
            fill: match self.group_fill.take() {
                Some(Some(fill)) => Some(fill),
                _ => None,
            },
        });
    }

    fn finish(&mut self) {
        let Some(mut shape) = self.current.take() else {
            return;
        };
        // A shape inside a group is not anchored itself: its own `xfrm` says
        // where it sits in the group's child space, and the group's transform
        // says where that is on the sheet.
        let (from, to) = match self.groups.last() {
            Some(group) => {
                let frame = group.child_frame(self.sp_off, self.sp_ext);
                shape.group = Some(GroupFrame {
                    from_col: group.anchor.0.0,
                    from_x: group.anchor.0.1,
                    from_row: group.anchor.0.2,
                    from_y: group.anchor.0.3,
                    to_col: group.anchor.1.0,
                    to_x: group.anchor.1.1,
                    to_row: group.anchor.1.2,
                    to_y: group.anchor.1.3,
                    anchor_size: group.anchor_size,
                    fx: frame[0],
                    fy: frame[1],
                    fw: frame[2],
                    fh: frame[3],
                });
                // Only a fallback: the renderer resolves `group` against the
                // real column widths, and these are the parser's approximation.
                let left = self.grid.col_start(group.anchor.0.0) + group.anchor.0.1;
                let top = self.grid.row_start(group.anchor.0.2) + group.anchor.0.3;
                let width = self.grid.col_start(group.anchor.1.0) + group.anchor.1.1 - left;
                let height = self.grid.row_start(group.anchor.1.2) + group.anchor.1.3 - top;
                let (from_col, from_x) = self.grid.col_at(left + frame[0] * width);
                let (from_row, from_y) = self.grid.row_at(top + frame[1] * height);
                let (to_col, to_x) = self.grid.col_at(left + (frame[0] + frame[2]) * width);
                let (to_row, to_y) = self.grid.row_at(top + (frame[1] + frame[3]) * height);
                ((from_col, from_x, from_row, from_y), (to_col, to_x, to_row, to_y))
            }
            None => self.resolve_box(),
        };
        shape.from_col = from.0;
        shape.from_x = from.1;
        shape.from_row = from.2;
        shape.from_y = from.3;
        shape.to_col = to.0;
        shape.to_x = to.1;
        shape.to_row = to.2;
        shape.to_y = to.3;
        // A sized anchor states the box outright, so the renderer draws that —
        // re-deriving it from the two cells ties it to column widths, which the
        // renderer measures in the browser and the parser only approximates;
        // where the two disagree, Excel's fixed size is the one that is right.
        if shape.group.is_none()
            && matches!(self.anchor, Some(AnchorKind::OneCell | AnchorKind::Absolute))
            && self.size.0 > 0.0
            && self.size.1 > 0.0
        {
            shape.size = Some(self.size);
        }

        if shape.kind.is_empty() {
            shape.kind = "rect".to_owned();
        }

        shape.fill = match self.fill.take() {
            Some(explicit) => explicit,
            // `idx="0"` means "no fill" in the style's own vocabulary; any
            // other index names an entry of the theme's `fillStyleLst`, which
            // a gradient entry turns into stops built from the referenced colour.
            None => self.refs.fill.as_ref().and_then(|(index, fill)| {
                (*index > 0).then(|| styled_fill(self.fill_styles.get(*index as usize - 1), fill))
            }),
        };
        if self.shape_group_fill {
            shape.fill = self.groups.last().and_then(|group| group.fill.clone());
            self.shape_group_fill = false;
        }
        shape.line = self.effective_line();

        // Empty paragraphs are kept — an empty one is a blank line, and a
        // callout that opens with two of them starts its text two lines down,
        // which is exactly where Excel puts it. Dropping them pulled the text
        // up onto the numbered markers those blank lines were making room for.
        // Only a frame with no text at all is not text.
        let paras = std::mem::take(&mut self.paras);
        let mut rtl = std::mem::take(&mut self.para_rtl);
        if !rtl.iter().any(|&flag| flag) {
            rtl.clear();
        }
        // The shape's default is its first paragraph's; a shape whose
        // paragraphs agree needs only that one value.
        let mut aligns = std::mem::take(&mut self.para_align);
        let align = aligns.first().cloned().unwrap_or_else(|| "left".to_owned());
        if aligns.iter().all(|value| value == &align) {
            aligns.clear();
        }
        let mut line_spacing = std::mem::take(&mut self.para_line);
        if let Some(default_line) = self.list_style_line.take() {
            for slot in &mut line_spacing {
                if slot.is_none() {
                    *slot = Some(default_line.clone());
                }
            }
        }
        if line_spacing.iter().all(Option::is_none) {
            line_spacing.clear();
        }
        if paras.iter().any(|para| !para.is_empty()) {
            shape.text = Some(Text {
                size_pt: self.text_size.unwrap_or(DEFAULT_TEXT_PT),
                color: self
                    .text_color
                    .take()
                    .or_else(|| self.refs.font.clone())
                    .unwrap_or_else(|| Fill::solid(BLACK.to_owned(), 1.0))
                    .color,
                align,
                aligns,
                rtl,
                paras,
                valign: self.text_valign.clone().unwrap_or_else(|| "top".to_owned()),
                wrap: self.text_wrap.unwrap_or(true),
                insets: self.text_insets.unwrap_or(DEFAULT_INSETS_EMU.map(emu_to_px)),
                family: self.text_family.take(),
                panose: self.text_panose.take(),
                charset: self.text_charset.take(),
                pitch: self.text_pitch.take(),
                ea: self.text_ea.take(),
                cs: self.text_cs.take(),
                vert: self.text_vert.take(),
                line_spacing,
            });
        }

        self.out.push(shape);
    }

    /// The shape's box as (col, x, row, y) for each corner. Two-cell anchors name
    /// both corners; the others carry a size, which has to be walked back into a
    /// second cell.
    fn resolve_box(&self) -> AnchorBox {
        let (start_col, start_col_off, start_row, start_row_off) = match self.anchor {
            Some(AnchorKind::Absolute) => {
                let (col, x) = self.grid.col_at(self.pos.0);
                let (row, y) = self.grid.row_at(self.pos.1);
                (col, x, row, y)
            }
            _ => (
                self.from.col,
                emu_to_px(self.from.col_off),
                self.from.row,
                emu_to_px(self.from.row_off),
            ),
        };

        if let Some(to) = self.to {
            return (
                (start_col, start_col_off, start_row, start_row_off),
                (to.col, emu_to_px(to.col_off), to.row, emu_to_px(to.row_off)),
            );
        }

        let right = self.grid.col_start(start_col) + start_col_off + self.size.0;
        let bottom = self.grid.row_start(start_row) + start_row_off + self.size.1;
        let (to_col, to_x) = self.grid.col_at(right);
        let (to_row, to_y) = self.grid.row_at(bottom);
        (
            (start_col, start_col_off, start_row, start_row_off),
            (to_col, to_x, to_row, to_y),
        )
    }

    fn effective_line(&self) -> Option<Stroke> {
        let spec = &self.line;
        if spec.none {
            return None;
        }
        // An explicit colour wins; failing that the style ref's, and failing that
        // a declared-but-uncoloured line is black, as DrawingML defines it.
        let (fill, from_ref) = match spec.color.clone() {
            Some(fill) => (fill, false),
            None => match self.refs.ln.as_ref() {
                Some((_, fill)) => (fill.clone(), true),
                None if spec.declared => (Fill::solid(BLACK.to_owned(), 1.0), false),
                None => return None,
            },
        };
        let width = spec.width.unwrap_or_else(|| {
            let index = match (from_ref, self.refs.ln.as_ref()) {
                (true, Some((index, _))) => *index,
                _ => 1,
            };
            self.ln_widths
                .get(index.saturating_sub(1) as usize)
                .copied()
                .unwrap_or(DEFAULT_LINE_PX)
        });
        Some(Stroke {
            color: fill.color,
            alpha: fill.alpha,
            width,
            dash: spec.dash.clone(),
            head: spec.head.clone(),
            tail: spec.tail.clone(),
            join: spec.join.clone(),
            miter_limit: spec.miter,
        })
    }

    /// Which slot a colour element fills, from where it sits in the tree.
    fn target(&self) -> Target {
        if let Some(slot) = self.ref_slot {
            return slot;
        }
        if self.stack.iter().any(|name| name == b"gs") {
            Target::GradientStop
        } else if self.stack.iter().any(|name| name == b"ln") {
            Target::Line
        } else if self.stack.iter().any(|name| name == b"rPr" || name == b"defRPr") {
            Target::Run
        } else if self.stack.iter().any(|name| name == b"fgClr") {
            Target::PatternFg
        } else if self.stack.iter().any(|name| name == b"bgClr") {
            Target::PatternBg
        } else {
            Target::Fill
        }
    }

    fn commit(&mut self, target: Target, fill: Fill) {
        match target {
            Target::Fill => {
                if self.in_group_props() {
                    if self.group_fill.is_none() {
                        self.group_fill = Some(Some(fill));
                    }
                } else if self.fill.is_none() {
                    self.fill = Some(Some(fill));
                }
            }
            Target::Line => self.line.color = Some(fill),
            Target::Run => {
                // A run's own colour beats a paragraph default, which beats
                // `lstStyle` — the last one read wins in the second case.
                if self.run.is_some() || self.text_color.is_none() || !self.in_list_style() {
                    self.text_color = Some(fill);
                }
            }
            Target::LnRef => self.refs.ln = Some((self.ref_index, fill)),
            Target::FillRef => self.refs.fill = Some((self.ref_index, fill)),
            Target::GradientStop => {
                if let Some((stops, _)) = self.gradient.as_mut()
                    && let Some(stop) = stops.last_mut()
                {
                    *stop = Stop {
                        pos: stop.pos,
                        color: fill.color,
                        alpha: fill.alpha,
                    };
                }
            }
            Target::FontRef => {
                if self.refs.font.is_none() {
                    self.refs.font = Some(fill);
                }
            }
            // A shadow's tint is not drawn, so it goes nowhere.
            Target::EffectRef => {}
            Target::PatternFg => {
                if let Some(pattern) = self.pattern.as_mut() {
                    pattern.fg = Some(fill.color);
                }
            }
            Target::PatternBg => {
                if let Some(pattern) = self.pattern.as_mut() {
                    pattern.bg = Some(fill.color);
                }
            }
        }
    }

    /// Applies `<a:shade>`, `<a:tint>`, `<a:lumMod>`, `<a:lumOff>` and
    /// `<a:alpha>`, which a colour element carries as children.
    fn modify(&mut self, name: &[u8], value: f64) {
        let Some((fill, _)) = self.pending.as_mut() else {
            return;
        };
        let name = String::from_utf8_lossy(name);
        if name == "alpha" {
            fill.alpha *= value;
        } else {
            fill.color = transform_color(&fill.color, &name, value);
        }
    }
}

/// A style fill: the theme's `fillStyleLst` entry for the index a shape's
/// `fillRef` names, with the referenced colour standing in for `phClr`.
///
/// A solid entry (no stops) takes the colour as it is; a gradient entry
/// transforms that colour with each stop's modifiers, which is how a shape
/// styled "Colored Fill – Accent 4" comes out a pale gradient rather than flat
/// orange. Measured against Excel's PDF: fillRef idx="2" on #FFC000 has stops
/// #FFD479, #FFD78E and #FFDD9C at 90°.
fn styled_fill(spec: Option<&ThemeFill>, base: &Fill) -> Fill {
    let Some(spec) = spec.filter(|spec| !spec.stops.is_empty()) else {
        return base.clone();
    };
    let stops: Vec<Stop> = spec
        .stops
        .iter()
        .map(|stop| {
            let mut color = base.color.clone();
            let mut alpha = base.alpha;
            for change in &stop.mods {
                if change.name == "alpha" {
                    alpha *= change.value;
                } else {
                    color = transform_color(&color, &change.name, change.value);
                }
            }
            Stop {
                pos: stop.pos,
                color,
                alpha,
            }
        })
        .collect();
    let first = stops.first().cloned().unwrap_or_else(|| Stop {
        pos: 0.0,
        color: base.color.clone(),
        alpha: base.alpha,
    });
    Fill {
        color: first.color,
        alpha: first.alpha,
        stops,
        angle: spec.angle,
        pattern: None,
        radial: None,
    }
}

/// Applies one DrawingML colour transform to a `#RRGGBB` colour the way Excel
/// does, as measured off shapes whose fill was one transform on a known colour:
///
/// - `tint` keeps a fraction of the colour and blends the rest toward white in
///   **linear light** — `<a:tint val="67000"/>` on #FFC000 comes out 255,216,155,
///   not the 255,234,171 an HSL walk gives.
/// - `shade` scales the linear channels by its fraction (#FFC000 at 80% → 231,174,0).
/// - `lumMod`/`lumOff`/`satMod`/`satOff` walk HSL; saturation is allowed past 1
///   before the channels clip (#FFC000 at 105% → 255,195,0).
pub fn transform_color(hex: &str, name: &str, value: f64) -> String {
    match name {
        "shade" => linear_light(hex, |channel| channel * value),
        "tint" => linear_light(hex, |channel| channel * value + (1.0 - value)),
        "lumMod" => with_luminance(hex, |l| l * value),
        "lumOff" => with_luminance(hex, |l| l + value),
        "satMod" => with_saturation(hex, |s| s * value),
        "satOff" => with_saturation(hex, |s| s + value),
        _ => hex.to_owned(),
    }
}

/// Runs a per-channel change in linear light, where Excel does its tinting and
/// shading, and comes back to sRGB.
fn linear_light(hex: &str, change: impl Fn(f64) -> f64) -> String {
    let to_linear = |c: f64| {
        if c <= 0.04045 {
            c / 12.92
        } else {
            ((c + 0.055) / 1.055).powf(2.4)
        }
    };
    let to_srgb = |c: f64| {
        if c <= 0.003_130_8 {
            c * 12.92
        } else {
            1.055 * c.powf(1.0 / 2.4) - 0.055
        }
    };
    let byte = |index: usize| {
        let linear = change(to_linear(f64::from(channel(hex, index)) / 255.0)).clamp(0.0, 1.0);
        (to_srgb(linear) * 255.0).round().clamp(0.0, 255.0) as u8
    };
    format!("#{:02X}{:02X}{:02X}", byte(0), byte(1), byte(2))
}

/// Reads a `<a:headEnd>` or `<a:tailEnd>`. `type="none"` is the file saying
/// there is no arrowhead, which is not the same as saying nothing at all.
pub fn read_arrow(element: &BytesStart) -> Option<Arrow> {
    let kind = attr(element, b"type").filter(|kind| kind != "none")?;
    Some(Arrow {
        kind,
        width: attr(element, b"w").unwrap_or_else(|| "med".to_owned()),
        length: attr(element, b"len").unwrap_or_else(|| "med".to_owned()),
    })
}

pub fn is_true(element: &BytesStart, name: &[u8]) -> bool {
    attr(element, name).is_some_and(|value| value == "1" || value == "true")
}

/// A boolean attribute, distinguishing "absent" from an explicit `0` — a run
/// that does not name `b` inherits the paragraph's, while `b="0"` turns it off.
pub fn bool_attr(element: &BytesStart, name: &[u8]) -> Option<bool> {
    attr(element, name).map(|value| value == "1" || value == "true")
}

pub fn emu_to_px(emu: f64) -> f64 {
    emu / EMU_PER_PX
}

pub fn align_of(value: &str) -> String {
    match value {
        "ctr" => "center",
        "r" | "just" => "right",
        _ => "left",
    }
    .to_owned()
}

pub fn parse_hex(value: &str) -> Option<String> {
    let digits = value.get(..6)?;
    digits
        .chars()
        .all(|ch| ch.is_ascii_hexdigit())
        .then(|| format!("#{}", digits.to_uppercase()))
}

/// DrawingML names its theme slots, and `tx1`/`bg1` are aliases for `dk1`/`lt1`.
pub fn scheme_slot(name: &str) -> Option<u32> {
    Some(match name {
        "lt1" | "bg1" => 0,
        "dk1" | "tx1" => 1,
        "lt2" | "bg2" => 2,
        "dk2" | "tx2" => 3,
        "accent1" => 4,
        "accent2" => 5,
        "accent3" => 6,
        "accent4" => 7,
        "accent5" => 8,
        "accent6" => 9,
        "hlink" => 10,
        "folHlink" => 11,
        _ => return None,
    })
}

pub fn channel(hex: &str, index: usize) -> u8 {
    u8::from_str_radix(&hex[1 + index * 2..3 + index * 2], 16).unwrap_or(0)
}

/// Multiplies every channel, which is what `<a:shade>` does.
pub fn with_luminance(hex: &str, change: impl FnOnce(f64) -> f64) -> String {
    let (h, s, l) = to_hsl(hex);
    from_hsl(h, s, change(l).clamp(0.0, 1.0))
}

pub fn with_saturation(hex: &str, change: impl FnOnce(f64) -> f64) -> String {
    let (h, s, l) = to_hsl(hex);
    // Not capped at 1: Excel lets saturation push the channels past their
    // range and clips them at the end, which is why satMod moves a pure colour.
    from_hsl(h, change(s).max(0.0), l)
}

pub fn to_hsl(hex: &str) -> (f64, f64, f64) {
    let (r, g, b) = (
        f64::from(channel(hex, 0)) / 255.0,
        f64::from(channel(hex, 1)) / 255.0,
        f64::from(channel(hex, 2)) / 255.0,
    );
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let l = (max + min) / 2.0;
    let delta = max - min;
    let s = if delta == 0.0 {
        0.0
    } else {
        delta / (1.0 - (2.0 * l - 1.0).abs())
    };
    let h = if delta == 0.0 {
        0.0
    } else if max == r {
        60.0 * (((g - b) / delta) % 6.0)
    } else if max == g {
        60.0 * ((b - r) / delta + 2.0)
    } else {
        60.0 * ((r - g) / delta + 4.0)
    };
    (((h % 360.0) + 360.0) % 360.0, s, l)
}

pub fn from_hsl(h: f64, s: f64, l: f64) -> String {
    let c = (1.0 - (2.0 * l - 1.0).abs()) * s;
    let x = c * (1.0 - (((h / 60.0) % 2.0) - 1.0).abs());
    let m = l - c / 2.0;
    let (r, g, b) = match h as u32 / 60 {
        0 => (c, x, 0.0),
        1 => (x, c, 0.0),
        2 => (0.0, c, x),
        3 => (0.0, x, c),
        4 => (x, 0.0, c),
        _ => (c, 0.0, x),
    };
    let byte = |value: f64| ((value + m) * 255.0).round().clamp(0.0, 255.0) as u8;
    format!("#{:02X}{:02X}{:02X}", byte(r), byte(g), byte(b))
}
