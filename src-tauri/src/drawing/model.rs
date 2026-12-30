use super::*;

/// Where a shape's anchor puts its box on the sheet.
///
/// Only the two-cell form is measured by cells. The sized forms carry their box
/// outright — the anchor's `ext` in pixels (EMU / 9525) — so the renderer draws
/// that size directly instead of re-deriving it from column widths, which the
/// parser can only approximate. Where the two disagreed, a picture came out
/// stretched (2026-12-10, 2026-12-30).
#[derive(Serialize, Clone, Debug, PartialEq)]
#[serde(tag = "kind", rename_all = "camelCase", rename_all_fields = "camelCase")]
pub enum Anchor {
    /// `twoCellAnchor`: the box is the cells and offsets themselves.
    TwoCell {
        from_col: u32,
        from_x: f64,
        from_row: u32,
        from_y: f64,
        to_col: u32,
        to_x: f64,
        to_row: u32,
        to_y: f64,
    },
    /// `oneCellAnchor`: top-left at a cell plus an offset into it, sized by `ext`.
    OneCell {
        col: u32,
        x: f64,
        row: u32,
        y: f64,
        width: f64,
        height: f64,
    },
    /// `absoluteAnchor`: top-left from the sheet's origin, sized by `ext`.
    Absolute { x: f64, y: f64, width: f64, height: f64 },
}

impl Default for Anchor {
    fn default() -> Self {
        Anchor::TwoCell {
            from_col: 0,
            from_x: 0.0,
            from_row: 0,
            from_y: 0.0,
            to_col: 0,
            to_x: 0.0,
            to_row: 0,
            to_y: 0.0,
        }
    }
}

/// One shape, picture or connector.
#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct Shape {
    /// The preset geometry (`rect`, `ellipse`, `borderCallout2`, …), `picture`
    /// for an image, or `frame` for a chart or table, which we do not draw.
    pub kind: String,
    /// The box this shape's anchor places, in the form the file anchors it. A
    /// shape inside a group reports the group's anchor, and `group` gives the
    /// shape's own box as fractions of it.
    pub anchor: Anchor,
    /// Degrees clockwise.
    pub rot: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// Absent when the shape has no fill, which is most of them.
    pub fill: Option<Fill>,
    pub line: Option<Stroke>,
    pub text: Option<Text>,
    /// Pictures only: the media part inside the workbook, e.g. `xl/media/image3.png`.
    pub media: Option<String>,
    /// Pictures only: the part of the image cut away, as fractions of it —
    /// `[left, top, right, bottom]`. Excel writes a negative side to extend the
    /// image past the box instead.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub crop: Option<[f64; 4]>,
    /// Set when the shape sits inside a group: its box as fractions of the
    /// anchor's box, which the renderer resolves with its own column widths.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub group: Option<GroupFrame>,
    /// Set when the file carries its own geometry instead of naming a preset:
    /// a guide list and one or more paths, in the path's own coordinates.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub custom: Option<CustomGeometry>,
    /// Preset adjustments in the order the preset declares them (`adj1`…), in
    /// the file's own units — hundred-thousandths. The renderer feeds them
    /// straight into the preset's formulas, which divide by 100000 themselves.
    pub adjust: Vec<f64>,
}

#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct CustomGeometry {
    /// `gdLst`: named values the points are built from, in evaluation order.
    pub guides: Vec<CustomGuide>,
    pub paths: Vec<CustomPath>,
}

#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct CustomGuide {
    pub name: String,
    pub formula: String,
}

#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct CustomPath {
    /// The path's own coordinate space, scaled onto the shape's box.
    pub w: f64,
    pub h: f64,
    /// `norm`, `none`, `lighten`, `darken`…; absent means `norm`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<String>,
    /// Absent means stroked.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stroke: Option<bool>,
    pub commands: Vec<CustomCommand>,
}

#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct CustomCommand {
    /// `moveTo`, `lnTo`, `cubicBezTo`, `quadBezTo`, `arcTo` or `close`.
    pub kind: String,
    /// Coordinates as the file wrote them: a number or a guide's name.
    pub points: Vec<[String; 2]>,
    /// `arcTo`'s `wR hR stAng swAng`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub arc: Option<[String; 4]>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct Fill {
    /// A solid colour, or a gradient's first stop.
    pub color: String,
    /// Excel's `<a:alpha>`: 1.0 is opaque.
    pub alpha: f64,
    /// The stops of a gradient, in order. Empty for a solid fill.
    pub stops: Vec<Stop>,
    /// A linear gradient's direction in degrees, clockwise from pointing right.
    pub angle: f64,
    /// A hatch pattern, when `<a:pattFill>` was what filled the shape.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pattern: Option<PatternFill>,
    /// A radial gradient (`<a:gradFill><a:path>`), when that is what filled it.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub radial: Option<RadialPath>,
}

/// `<a:path path="circle|rect|shape"><a:fillToRect …/>` — a gradient that runs
/// outwards from a focus instead of along a line.
///
/// Measured against Excel's own render: `circle` is a circle through the four
/// corners (radius = half the box's diagonal), while `rect` and `shape` reach
/// the last stop at the box's edges — an ellipse inscribed in it.
#[derive(Serialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct RadialPath {
    /// `circle`, `rect` or `shape`.
    pub kind: String,
    /// `fillToRect` as fractions — left, top, right, bottom insets from the
    /// box. The gradient's centre is the middle of what is left.
    pub focus: [f64; 4],
}

/// `<a:pattFill prst>` — one of DrawingML's 54 preset patterns.
///
/// The renderer carries an 8×8 mask per `prst`, measured off Excel's own
/// picture. Unlike a cell's fill, a shape's pattern is anchored at the shape's
/// top-left and does not grow with the zoom.
#[derive(Serialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct PatternFill {
    /// The `prst` value, e.g. `ltUpDiag`.
    pub kind: String,
    /// The hatch colour (`<a:fgClr>`); black when the file says nothing.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fg: Option<String>,
    /// The ground under it (`<a:bgClr>`); white when the file says nothing.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bg: Option<String>,
}

#[derive(Serialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct Stop {
    /// 0 to 1 across the shape.
    pub pos: f64,
    pub color: String,
    pub alpha: f64,
}

impl Fill {
    /// A plain colour, with no gradient behind it.
    pub fn solid(color: String, alpha: f64) -> Self {
        Self {
            color,
            alpha,
            ..Self::default()
        }
    }
}

#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct Stroke {
    pub color: String,
    pub alpha: f64,
    pub width: f64,
    /// The file's own preset name (`dash`, `lgDash`, `sysDot`, …); the renderer
    /// turns it into a dash pattern.
    pub dash: Option<String>,
    /// Arrowheads. Without these every arrow in a transition diagram is a bare
    /// line pointing nowhere.
    pub head: Option<Arrow>,
    pub tail: Option<Arrow>,
    /// How the line joins its segments: `miter` (the default), `round` or
    /// `bevel`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub join: Option<String>,
    /// A miter join's limit, as a multiple of the line width. Excel draws with
    /// 8 when the file does not say, where SVG's own default is 4.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub miter_limit: Option<f64>,
}

/// An arrowhead at one end of a line, as the file names it.
#[derive(Serialize, Clone, Debug, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct Arrow {
    /// `triangle`, `stealth`, `diamond`, `oval` or `arrow`.
    pub kind: String,
    /// `sm`, `med` or `lg`.
    pub width: String,
    pub length: String,
}

/// A shape's text. Paragraphs are kept apart so the renderer can lay out lines;
/// the styling is shared, since real documents do not vary it within one shape.
#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct Text {
    pub paras: Vec<Vec<Run>>,
    /// Points, before the 96/72 conversion.
    pub size_pt: f64,
    pub color: String,
    /// `left`, `center` or `right`. The shape's default, which the container
    /// uses; a paragraph that names its own is in `aligns`.
    pub align: String,
    /// One alignment per paragraph, when they are not all the default.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub aligns: Vec<String>,
    /// `top`, `middle` or `bottom`.
    pub valign: String,
    /// Whether the text wraps at the shape's edge. Excel's `wrap="none"` lets it
    /// spill out, the way an unstyled cell does.
    pub wrap: bool,
    /// `lIns`, `tIns`, `rIns`, `bIns` in pixels.
    pub insets: [f64; 4],
    /// The face the shape's own `defRPr` names, for runs that name none.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub family: Option<String>,
    /// The face's own classification — `panose`, `charset` and `pitchFamily` —
    /// which says what to fall back to when the named face is not installed.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub panose: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub charset: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pitch: Option<u32>,
    /// The east asian and complex-script faces beside the latin one. A browser
    /// picks a face per character, so listing them in this order is how Excel's
    /// own latin/ea split is reproduced.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub ea: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cs: Option<String>,
    /// One flag per paragraph: whether its base direction is right-to-left,
    /// which changes the bidi order of mixed text. Empty when all are left.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub rtl: Vec<bool>,
    /// `bodyPr/@vert`: how Excel stacks or turns the text. Absent for horizontal
    /// text, which is also what `horz` means.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vert: Option<String>,
    /// One entry per paragraph in `paras`: its `a:lnSpc`, or `None` when it
    /// names none. Empty when no paragraph in the shape carries one.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub line_spacing: Vec<Option<LineSpacing>>,
}

/// A paragraph's `a:lnSpc`: either a multiple of the font's single-line height
/// (`spcPct`, 1.0 = 100%) or an exact size (`spcPts`, in points).
#[derive(Serialize, Clone, Debug, PartialEq)]
#[serde(rename_all = "camelCase", tag = "kind")]
pub enum LineSpacing {
    Percent { value: f64 },
    Points { value: f64 },
}

#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct Run {
    pub text: String,
    pub bold: bool,
    pub italic: bool,
    /// `<a:latin typeface>`: the face this run is written in.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub panose: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub charset: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pitch: Option<u32>,
    /// The east asian and complex-script faces beside the latin one. A browser
    /// picks a face per character, so listing them in this order is how Excel's
    /// own latin/ea split is reproduced.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub ea: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cs: Option<String>,
}
