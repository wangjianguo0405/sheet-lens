use super::*;

/// Horizontal/vertical placement copied from the cell's style. `None` means the
/// style did not say, leaving the grid to pick a sensible default.
#[derive(Serialize, Clone, Copy, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct Align {
    pub horizontal: Option<&'static str>,
    pub vertical: Option<&'static str>,
    /// Indent levels. One level is three spaces of the cell's font, and Excel
    /// spends it on the side the text is pinned to — the right for a
    /// right-aligned cell, the left otherwise. Leaving this out put every
    /// right-aligned, indented number a whole unit too close to the border.
    pub indent: u8,
    pub wrap: bool,
    /// `<alignment shrinkToFit>`: Excel scales the font down until the cell's
    /// one line fits. The standard makes it inapplicable to a cell holding
    /// several lines, so a wrapping cell ignores it.
    pub shrink: bool,
    /// `<alignment textRotation>`, as degrees turned counter-clockwise — a
    /// negative angle turns the other way. Excel stores 0–90 for one direction
    /// and 91–180 for the angles its own dialog calls −1 to −90, so 180 is the
    /// "-90" a reader arrives at there.
    pub rotation: i16,
    /// `textRotation="255"`: the characters one below the next, each upright,
    /// rather than the line turned as a whole. It is not an angle, which is why
    /// it has a field of its own.
    pub stacked: bool,
    /// `<alignment readingOrder>`: 0 is the context (left-to-right here), 1 is
    /// explicitly left-to-right and 2 is right-to-left. Only 2 changes a
    /// drawing: it sets the paragraph's bidi base direction, reordering mixed
    /// text (`abc` + Hebrew) without changing the cell's alignment.
    pub reading_order: u8,
    /// `<alignment justifyLastLine>`, for a `distributed` cell. Excel's own
    /// files leave the attribute out and still stretch the last line, so an
    /// absent value means "yes"; only an explicit `0` leaves it short.
    pub justify_last_line: Option<bool>,
}

/// One side of a cell's border, already reduced to what CSS needs.
#[derive(Serialize, Clone, PartialEq, Eq, Hash, Debug)]
#[serde(rename_all = "camelCase")]
pub struct BorderEdge {
    /// A CSS `border-style`.
    pub line: &'static str,
    pub width: u8,
    /// Excel's border precedence. Two cells share an edge and only one line is
    /// drawn, so the heavier of the two wins.
    pub rank: u8,
    pub color: Option<String>,
}

#[derive(Serialize, Clone, Default, PartialEq, Eq, Hash, Debug)]
#[serde(rename_all = "camelCase")]
pub struct CellBorder {
    pub top: Option<BorderEdge>,
    pub right: Option<BorderEdge>,
    pub bottom: Option<BorderEdge>,
    pub left: Option<BorderEdge>,
    /// Excel's one diagonal rule. `<diagonal>` carries its style; the two flags
    /// on `<border>` say which corners it joins, and both may be set — that is
    /// the crossing pair. Measured off `CopyPicture`: on a merged region the
    /// line runs across the whole region, not just the anchor cell.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub diagonal: Option<BorderEdge>,
    #[serde(skip_serializing_if = "is_false")]
    pub diagonal_up: bool,
    #[serde(skip_serializing_if = "is_false")]
    pub diagonal_down: bool,
}

/// One of Excel's 18 hatch patterns, as `<patternFill patternType>` spells it.
///
/// The masks themselves are in the renderer, measured off Excel's own picture:
/// an 8×8 tile of the pattern colour over the background colour, anchored at
/// the sheet's own origin so the lines run unbroken across cell edges.
#[derive(Serialize, Clone, PartialEq, Eq, Hash, Debug)]
#[serde(rename_all = "camelCase")]
pub struct CellPattern {
    /// The `<patternFill patternType>` name, e.g. `lightUp` or `gray0625`.
    pub kind: &'static str,
    /// The pattern's own colour — `<fgColor>`, Excel's `PatternColor`.
    pub fg: String,
    /// The ground under the pattern — `<bgColor>`, Excel's `Interior.Color`.
    pub bg: String,
}

/// One `<fill>` entry in the styles table.
#[derive(Clone)]
pub enum FillSpec {
    Solid(String),
    Pattern(CellPattern),
}

#[derive(Serialize, Clone, Default, Debug)]
#[serde(rename_all = "camelCase")]
pub struct CellStyle {
    pub horizontal: Option<&'static str>,
    pub vertical: Option<&'static str>,
    /// Indent levels; the renderer turns each into three spaces of the font.
    pub indent: u8,
    pub wrap: bool,
    pub shrink: bool,
    /// Degrees turned counter-clockwise, from `<alignment textRotation>`; left
    /// out entirely for the cell that draws flat, which is nearly all of them.
    #[serde(skip_serializing_if = "is_zero")]
    pub rotation: i16,
    /// `textRotation="255"`: characters one below the next, each upright.
    #[serde(skip_serializing_if = "is_false")]
    pub stacked: bool,
    /// `readingOrder="2"`: lay the cell's text out right-to-left. Omitted for
    /// the flat left-to-right cells, which are nearly all of them.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub reading_order: Option<u8>,
    /// `<justifyLastLine="0"/>` on a distributed cell: leave the last line
    /// short. Only written when the file says so — Excel's own files stretch
    /// every line and write no attribute at all.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub justify_last_line: Option<bool>,
    pub bold: bool,
    pub italic: bool,
    pub strike: bool,
    /// `single` or `double`; absent when the font has no underline.
    pub underline: Option<&'static str>,
    /// The accounting forms of the two above: Excel draws that rule across the
    /// whole cell instead of under the text, and a little lower. Measured off
    /// `CopyPicture` (`fonts-deco.xlsx`): the rule spans the cell's inner width
    /// and sits 0.0375 em below the text underline.
    #[serde(skip_serializing_if = "is_false")]
    pub underline_accounting: bool,
    /// `superscript` or `subscript` for a font that draws raised or lowered at
    /// two thirds of its size. Excel keeps the stored size; the scale is a
    /// drawing rule, measured off `CopyPicture`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vert_align: Option<&'static str>,
    /// Only set when the cell's font differs from the workbook default, which
    /// is the difference between a 22pt title and body text.
    pub size_px: Option<f64>,
    /// Likewise only set when it differs from the workbook's own family. It
    /// matters twice over: Excel draws the cell in this font, and measures an
    /// `indent` in this font's spaces — ＭＳ ゴシック's space is a full half an
    /// em where 游ゴシック's is under a third, so the two indent differently.
    pub family: Option<String>,
    pub color: Option<String>,
    /// The cell's background, from a solid fill.
    pub fill: Option<String>,
    /// A hatch pattern in place of a flat background. A cell has one or the
    /// other, never both.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pattern: Option<CellPattern>,
    /// Its number format, when one applies. Dates are stored as serial numbers
    /// and only this says how to show them.
    pub format: Option<String>,
    pub border: Option<CellBorder>,
}

/// Serde leaves a field out when it still holds the value a flat cell has.
pub fn is_zero(value: &i16) -> bool {
    *value == 0
}

pub fn is_false(value: &bool) -> bool {
    !*value
}

// Hand-written so styles can be deduplicated in a map. `size_px` is a finite
// measurement, so claiming `Eq` is sound here even though `f64` is only
// `PartialEq`.
impl PartialEq for CellStyle {
    fn eq(&self, other: &Self) -> bool {
        self.horizontal == other.horizontal
            && self.vertical == other.vertical
            && self.indent == other.indent
            && self.wrap == other.wrap
            && self.shrink == other.shrink
            && self.rotation == other.rotation
            && self.stacked == other.stacked
            && self.reading_order == other.reading_order
            && self.justify_last_line == other.justify_last_line
            && self.bold == other.bold
            && self.italic == other.italic
            && self.strike == other.strike
            && self.underline == other.underline
            && self.underline_accounting == other.underline_accounting
            && self.vert_align == other.vert_align
            && self.size_px == other.size_px
            && self.family == other.family
            && self.color == other.color
            && self.fill == other.fill
            && self.pattern == other.pattern
            // The number format is part of the style: two cells that differ
            // only in it are drawn with different text — one `2026/10/26`, the
            // other `10/26/2026` — so leaving it out made the first one on the
            // sheet the format of every date after it.
            && self.format == other.format
            && self.border == other.border
    }
}

impl Eq for CellStyle {}

impl std::hash::Hash for CellStyle {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.horizontal.hash(state);
        self.vertical.hash(state);
        self.indent.hash(state);
        self.wrap.hash(state);
        self.shrink.hash(state);
        self.rotation.hash(state);
        self.stacked.hash(state);
        self.reading_order.hash(state);
        self.justify_last_line.hash(state);
        self.bold.hash(state);
        self.italic.hash(state);
        self.strike.hash(state);
        self.underline.hash(state);
        self.underline_accounting.hash(state);
        self.vert_align.hash(state);
        self.size_px.map(f64::to_bits).hash(state);
        self.family.hash(state);
        self.color.hash(state);
        self.fill.hash(state);
        self.pattern.hash(state);
        self.format.hash(state);
        self.border.hash(state);
    }
}

impl CellStyle {
    pub fn is_empty(&self) -> bool {
        self.horizontal.is_none()
            && self.vertical.is_none()
            && self.indent == 0
            && !self.wrap
            && !self.shrink
            && self.rotation == 0
            && !self.stacked
            && self.reading_order.is_none()
            && self.justify_last_line.is_none()
            && !self.bold
            && !self.italic
            && !self.strike
            && self.underline.is_none()
            && !self.underline_accounting
            && self.vert_align.is_none()
            && self.size_px.is_none()
            && self.family.is_none()
            && self.color.is_none()
            && self.fill.is_none()
            && self.pattern.is_none()
            && self.format.is_none()
            && self.border.is_none()
    }
}

/// A merged block, anchored at its top-left cell.
#[derive(Serialize, Clone, PartialEq, Eq, Debug)]
#[serde(rename_all = "camelCase")]
pub struct MergeRect {
    pub row: u32,
    pub col: u32,
    pub rows: u32,
    pub cols: u32,
}

/// One data-validation rule and the cells it governs.
#[derive(Serialize, Clone, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct DataValidation {
    pub ranges: Vec<MergeRect>,
    /// `list`, `whole`, `decimal`, `date`, `time`, `textLength`, `custom` or
    /// `none`.
    pub kind: String,
    /// The rule's own formula, as written: a quoted list such as `"a,b"`, a
    /// range, or an expression.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula1: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula2: Option<String>,
    pub allow_blank: bool,
    /// The file's `showDropDown` — **inverted**, as Excel writes it: setting it
    /// hides the in-cell dropdown (`InCellDropdown = False` writes `"1"`).
    pub hide_dropdown: bool,
    pub show_input: bool,
    pub show_error: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub prompt_title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub prompt: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error_title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error: Option<String>,
}

/// The sheet's autofilter: `row` holds the filter buttons, `rows` counts the
/// whole range including that header row.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct AutoFilter {
    pub row: u32,
    pub col: u32,
    pub rows: u32,
    pub cols: u32,
    /// Absolute column index -> values the file already filters on. `colId` in
    /// the XML is relative to the filter range, so it is rebased here.
    pub applied: HashMap<u32, Vec<String>>,
    /// Columns filtered by a condition (`<customFilters>`, e.g. "> 20") rather
    /// than by a value list. Only the button's funnel depends on this: the rows
    /// such a filter hides are already the file's `hidden` rows.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub custom: Vec<u32>,
    /// Columns whose drop-down the file hides (`showButton="0"`), absolute.
    /// Excel writes one for every column a merged header covers, so that the
    /// region shows a single button at its right edge rather than one per
    /// column.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub hidden_buttons: Vec<u32>,
}

impl SheetLayout {
    /// What Excel prints when the sheet defines no `_xlnm.Print_Area`, and so
    /// also what it shades around.
    ///
    /// Excel's used range — what `Ctrl+End` jumps to — covers every cell the
    /// sheet *formats*, not only the ones holding a value. Measured in Excel on
    /// a cover sheet whose values stop at row 36: `Ctrl+End` lands on `AW44`,
    /// the shading and the page's edge both run to row 44, and the earlier
    /// reading that only value-bearing cells counted put that edge four rows
    /// too high. Merged ranges already extend the extent, which is what holds a
    /// merged banner open to the sheet's last column.
    pub fn print_region(&self) -> Option<MergeRect> {
        (self.rows > 0 && self.cols > 0).then_some(MergeRect {
            row: 0,
            col: 0,
            rows: self.rows,
            cols: self.cols,
        })
    }

    /// The style index for a cell, following Excel's cell → row → column rule.
    pub fn style_index(&self, row: u32, col: u32) -> Option<u32> {
        if let Some(found) = self
            .cell_runs
            .get(&row)
            .and_then(|runs| runs.iter().find(|run| col >= run[0] && col <= run[1]))
        {
            return Some(found[2]);
        }
        if let Some(found) = self.row_styles.get(&row) {
            return Some(*found);
        }
        self.col_styles
            .iter()
            .find(|run| col >= run.from && col <= run.to)
            .map(|run| run.style)
    }

    /// The cell's number format, when one applies.
    pub fn format_at(&self, row: u32, col: u32) -> Option<&str> {
        let index = self.style_index(row, col)?;
        self.styles.get(index as usize)?.format.as_deref()
    }
}

/// A run of columns sharing a default style.
#[derive(Serialize, Clone, Debug)]
#[serde(rename_all = "camelCase")]
pub struct ColumnStyle {
    pub from: u32,
    pub to: u32,
    pub style: u32,
}

impl Styles {
    /// The viewer's style for one `cellXfs` entry, or `None` when the entry
    /// says nothing this grid would draw differently.
    pub fn cell_style(&self, index: usize, default_font_px: f64) -> Option<CellStyle> {
        let entry = self.resolved(self.xfs.get(index)?);
        let font = self.fonts.get(entry.font_id);
        let size_px = font
            .and_then(|font| font.size_pt)
            .map(points_to_font_px)
            .filter(|px| (px - default_font_px).abs() > 0.01);
        let default_family = self.fonts.first().and_then(|font| font.name.as_deref());
        let family = font
            .and_then(|font| font.name.clone())
            .filter(|name| Some(name.as_str()) != default_family);
        let (fill, pattern) = match self.fills.get(entry.fill_id).cloned().flatten() {
            Some(FillSpec::Solid(color)) => (Some(color), None),
            Some(FillSpec::Pattern(pattern)) => (None, Some(pattern)),
            None => (None, None),
        };
        let style = CellStyle {
            horizontal: entry.align.horizontal,
            vertical: entry.align.vertical,
            indent: entry.align.indent,
            wrap: entry.align.wrap,
            shrink: entry.align.shrink,
            rotation: entry.align.rotation,
            stacked: entry.align.stacked,
            reading_order: (entry.align.reading_order != 0).then_some(entry.align.reading_order),
            justify_last_line: entry.align.justify_last_line,
            bold: font.is_some_and(|font| font.bold),
            italic: font.is_some_and(|font| font.italic),
            strike: font.is_some_and(|font| font.strike),
            underline: font.and_then(|font| font.underline),
            underline_accounting: font.is_some_and(|font| font.accounting),
            vert_align: font.and_then(|font| font.vert_align),
            size_px,
            family,
            color: font.and_then(|font| font.color.clone()),
            fill,
            pattern,
            format: self
                .num_formats
                .get(&entry.num_fmt_id)
                .cloned()
                .or_else(|| builtin_date_format(entry.num_fmt_id))
                .or_else(|| builtin_number_format(entry.num_fmt_id)),
            border: self.borders.get(entry.border_id).and_then(|b| b.clone()),
        };
        (!style.is_empty()).then_some(style)
    }

    /// A cell format with the properties it does not apply taken from the named
    /// style it points at.
    ///
    /// Excel's inheritance is one level deeper than cell → row → column: every
    /// `cellXfs` entry carries an `xfId` into `cellStyleXfs`, plus an `apply…`
    /// flag per property saying whether its own value is the one to use. With
    /// the flag off, the ids written beside it are leftovers from whatever the
    /// format was built on, and reading those draws the cell in the wrong font.
    ///
    /// Only an explicit `apply…="0"` inherits — see `Xf` for what a missing
    /// flag means.
    pub fn resolved(&self, entry: &Xf) -> Xf {
        let Some(named) = self.style_xfs.get(entry.style_id) else {
            return entry.clone();
        };
        let pick = |apply: Option<bool>, own: usize, named: usize| match apply {
            Some(false) => named,
            _ => own,
        };
        Xf {
            align: match entry.apply_align {
                Some(false) => named.align,
                _ => entry.align,
            },
            border_id: pick(entry.apply_border, entry.border_id, named.border_id),
            font_id: pick(entry.apply_font, entry.font_id, named.font_id),
            fill_id: pick(entry.apply_fill, entry.fill_id, named.fill_id),
            num_fmt_id: match entry.apply_number {
                Some(false) => named.num_fmt_id,
                _ => entry.num_fmt_id,
            },
            ..entry.clone()
        }
    }
}

/// Stores `style` once and returns its index, so the payload carries each
/// distinct style a single time.
pub fn intern(styles: &mut Vec<CellStyle>, ids: &mut HashMap<CellStyle, u32>, style: CellStyle) -> u32 {
    if let Some(found) = ids.get(&style) {
        return *found;
    }
    styles.push(style.clone());
    let index = styles.len() as u32 - 1;
    ids.insert(style, index);
    index
}

/// A `state="split"` pane (View > Split), as ECMA-376 §18.3.1.66 writes it.
///
/// Unlike a frozen pane its `xSplit`/`ySplit` are **positions**, in 1/20 pt
/// from the sheet's top-left, not counts of frozen rows or columns. The
/// position is converted where the column widths are known — the renderer, not
/// here — because the digit width that turns them into pixels is a font metric
/// the file does not carry.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct SplitPane {
    pub x_twips: f64,
    pub y_twips: f64,
    /// `topLeftCell`: the top-left visible cell of the bottom-right pane.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top_left: Option<[u32; 2]>,
}

#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct SheetLayout {
    /// The sheet's real extent. calamine's range only spans cells that hold a
    /// value, so a column kept alive purely by styling or a merge — which is
    /// how tables close off their right edge — vanishes from it.
    pub rows: u32,
    pub cols: u32,
    /// Columns arrive in the file's own unit — a multiple of the workbook
    /// font's maximum digit width — and stay in it: only the renderer, which
    /// can measure that font, knows how many pixels one of them is.
    pub default_col_width_chars: f64,
    pub default_row_height_px: f64,
    /// The workbook's default font. Rendered at the file's own size so the grid
    /// matches Excel's scale instead of imposing one — and measured for the
    /// digit width that turns column widths into pixels.
    pub font_family: Option<String>,
    pub font_size_px: f64,
    /// Excel's View > Gridlines setting. Most design documents turn it off, and
    /// then only the borders the author drew are visible.
    pub show_grid_lines: bool,
    /// Excel's View > Headings setting: whether the row numbers and column
    /// letters are drawn at all. Absent means the default, which is on.
    pub show_headings: bool,
    /// The zoom the sheet is left at, in percent (`<sheetView zoomScale>`).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub zoom_scale: Option<u16>,
    /// The first cell of the scrolling view, as `[row, col]` — Excel opens the
    /// sheet scrolled here rather than at A1.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub view_top_left: Option<[u32; 2]>,
    /// How many rows and columns the sheet view freezes at the top and left.
    /// Excel's `state="frozen"` pane; a *split* pane leaves nothing pinned in
    /// this viewer, since it repeats one region rather than holding rows still.
    pub frozen_rows: u32,
    pub frozen_cols: u32,
    /// The file's own View > Split, if it was saved that way. A split and a
    /// freeze are different states of the same `<pane>` element.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub split: Option<SplitPane>,
    /// Column index -> width in characters, for columns with an explicit width.
    pub col_widths_chars: HashMap<u32, f64>,
    /// Row index -> height in pixels, for rows with an explicit height.
    pub row_heights_px: HashMap<u32, f64>,
    pub merges: Vec<MergeRect>,
    /// Data-validation rules: what a cell accepts, and the prompt or dropdown
    /// Excel offers for it.
    pub validations: Vec<DataValidation>,
    /// The workbook's defined names as this sheet sees them, name -> formula.
    /// A list validation may name one instead of writing out a range.
    #[serde(skip_serializing_if = "HashMap::is_empty")]
    pub names: HashMap<String, String>,
    /// Rows the file hides. Excel draws none of them and skips their numbers —
    /// there is no marker at the boundary, so the gap is the only sign. A
    /// hidden row keeps whatever height it had, which is what unhiding puts
    /// back; one that never had a height comes back at the sheet's default.
    pub hidden_rows: Vec<u32>,
    /// Columns the file hides, which it writes as `width="0"` as well.
    pub hidden_cols: Vec<u32>,
    pub auto_filter: Option<AutoFilter>,
    /// `_xlnm.Print_Area`, or the used range where the sheet defines none —
    /// Excel prints the used range in that case and shades around it just the
    /// same. The shade replaces each cell's own background rather than sitting
    /// under it.
    pub print_area: Option<MergeRect>,
    /// The distinct cell styles in use. Cells index into this rather than each
    /// carrying a copy — repeating one style per cell made the payload 4.6 MB
    /// on a sheet with 18k styled cells.
    pub styles: Vec<CellStyle>,
    /// Per row, runs of consecutive columns sharing one style, as
    /// `[fromCol, toCol, styleIndex]`. A flat per-cell map cost one entry per
    /// cell — 110k of them on one sheet — while runs collapse a filled row
    /// into a single entry.
    pub cell_runs: HashMap<u32, Vec<[u32; 3]>>,
    /// Rows that declare a default style, applied to the cells in them that
    /// declare none of their own. Excel inherits cell -> row -> column, and
    /// reading only the cell level left holes in filled rows.
    pub row_styles: HashMap<u32, u32>,
    /// Column runs that declare a default style, same rule.
    pub col_styles: Vec<ColumnStyle>,
    /// The shapes and pictures the sheet floats above its cells, in the order
    /// Excel draws them — later ones sit on top.
    pub drawings: Vec<crate::drawing::Shape>,
    /// The `r:id` of the sheet's drawing part, resolved while parsing and then
    /// used to read it in. Not part of what the grid sees.
    #[serde(skip)]
    pub drawing_rel: Option<String>,
    /// The `r:id` of the sheet's legacy VML part, the same way — its notes are
    /// folded into `notes` before this is cleared.
    #[serde(skip)]
    pub legacy_rel: Option<String>,
    /// Cells that state a formula, by `(row, col)`, whether or not the file
    /// shipped a value with it. Excel works those out when it opens the file,
    /// and a workbook that recalculates on load has cached values that are
    /// known to be out of date — `cells` decides which of the two to show. Not
    /// part of what the grid sees: the payload carries no formulas.
    #[serde(skip)]
    pub formulas: HashMap<(u32, u32), String>,
    /// Cells carrying a note. Excel marks each with a small red triangle in the
    /// cell's top-right corner, which is all a note draws until it is hovered.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub notes: Vec<NoteCell>,
    /// Cells that jump somewhere when clicked, from the sheet's `<hyperlinks>`.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub hyperlinks: Vec<Hyperlink>,
    /// Cells whose text is written as several runs, each with its own colour or
    /// font. Per cell, not per string: a file may spell the same text twice with
    /// different formatting — a breadcrumb whose current page is red — and the
    /// text alone cannot tell the two apart. Sparse by nature.
    pub rich_cells: Vec<RichCell>,
    /// Cells a data-bar rule draws a bar in, with the share of the cell's width
    /// the bar takes. Sparse by nature.
    pub data_bars: Vec<DataBarCell>,
    /// Cells an icon-set rule marks, with the family and the level drawn.
    pub icons: Vec<IconCell>,
    /// Excel's outline (Data > Group). Absent when the sheet groups nothing —
    /// which is every workbook in the corpus — so the payload of those files is
    /// untouched.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline: Option<Outline>,
    /// How the sheet is laid out for printing. Page Break Preview draws its
    /// breaks and page numbers from this, and the page layout view lays the
    /// sheet out on these pages.
    pub page_setup: PageSetup,
}

/// The paper a sheet prints on, and where Excel breaks it into pages.
///
/// Everything here is the file's own answer. Where the file says nothing the
/// ECMA-376 defaults apply — Letter paper, portrait, 100%, the standard
/// margins — because that is what a reader that never met this printer has to
/// assume. Excel writes `pageMargins` into every sheet and `pageSetup` into
/// almost all of them, so the defaults rarely decide anything.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct PageSetup {
    /// `ST_PaperSize`; 9 is A4, 1 is Letter.
    pub paper_size: u16,
    pub landscape: bool,
    /// Percent, 10–400. Ignored when `fit_to_page` is set.
    pub scale: u16,
    /// `<pageSetUpPr fitToPage="1"/>`: the sheet is scaled to fit the given
    /// number of pages rather than printed at a fixed percentage.
    pub fit_to_page: bool,
    /// How many pages wide and tall the fit may use. ECMA-376 defaults both to
    /// one, and Excel leaves the attributes out when they are one — so a sheet
    /// that only says `fitToPage="1"` means "one page", not "as many as it
    /// takes". An explicit `0` is what asks for automatic.
    pub fit_to_width: u16,
    pub fit_to_height: u16,
    /// `overThenDown`: pages number across before they number down.
    pub page_order_over_then_down: bool,
    pub margins: PageMargins,
    pub print_options: PrintOptions,
    /// Rows and columns a manual break falls after, zero-based. Excel stores
    /// only the breaks somebody placed; automatic ones are worked out from the
    /// paper and are not in the file at all.
    pub row_breaks: Vec<u32>,
    pub col_breaks: Vec<u32>,
    /// `_xlnm.Print_Titles`: the rows and columns repeated on every page.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub print_titles: Option<PrintTitles>,
    /// Dots per inch the sheet is laid out for, from the printer settings the
    /// file was saved with (`printerSettings*.bin`). `None` when the workbook
    /// carries none, or when the stored value is a resolution code
    /// (`DMRES_HIGH` and friends) rather than a DPI.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub print_dpi: Option<u16>,
}

impl Default for PageSetup {
    fn default() -> Self {
        Self {
            paper_size: 1,
            landscape: false,
            scale: 100,
            fit_to_page: false,
            fit_to_width: 1,
            fit_to_height: 1,
            page_order_over_then_down: false,
            margins: PageMargins::default(),
            print_options: PrintOptions::default(),
            row_breaks: Vec::new(),
            col_breaks: Vec::new(),
            print_titles: None,
            print_dpi: None,
        }
    }
}

/// Page margins in inches, as `<pageMargins>` writes them.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct PageMargins {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

impl Default for PageMargins {
    fn default() -> Self {
        Self {
            left: 0.75,
            right: 0.75,
            top: 1.0,
            bottom: 1.0,
            header: 0.5,
            footer: 0.5,
        }
    }
}

/// What a page carries besides the cells themselves.
#[derive(Serialize, Clone, Default)]
#[serde(rename_all = "camelCase")]
pub struct PrintOptions {
    pub horizontal_centered: bool,
    pub vertical_centered: bool,
    pub headings: bool,
    pub grid_lines: bool,
}

/// Rows and columns repeated on every page, as zero-based inclusive bounds.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct PrintTitles {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rows: Option<[u32; 2]>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cols: Option<[u32; 2]>,
}

/// The sheet's outline groups, as the file records them.
///
/// A group is not written as a range: `<row outlineLevel="1">` marks each
/// detail row, and the row beside the group carries `collapsed="1"` when the
/// group is closed. Detail rows are `hidden="1"` while collapsed, but the
/// levels are what say where a group begins and ends, so they are kept as they
/// are and the renderer builds the bands.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct Outline {
    pub rows: Vec<OutlineRow>,
    pub cols: Vec<OutlineCol>,
    /// Excel's default is a summary below and to the right of the detail; the
    /// other side is what `<outlinePr summaryBelow="0">` asks for.
    pub summary_below: bool,
    pub summary_right: bool,
}

/// One row's outline facts. Rows at level 0 with nothing else to say are not
/// listed at all.
#[derive(Serialize, Clone)]
pub struct OutlineRow {
    pub row: u32,
    /// 1-based; 0 is outside any group.
    pub level: u8,
    /// Set on the summary row of a closed group.
    pub collapsed: bool,
}

/// One `<col>` run's outline facts, in the file's own `min`/`max` terms.
#[derive(Serialize, Clone)]
pub struct OutlineCol {
    pub from: u32,
    pub to: u32,
    pub level: u8,
    pub collapsed: bool,
}

/// One cell's note: where Excel marks it, and where hovering shows it.
///
/// A cell, or a range, that jumps somewhere when clicked.
#[derive(Serialize, Clone, Debug)]
#[serde(rename_all = "camelCase")]
pub struct Hyperlink {
    pub row: u32,
    pub col: u32,
    pub rows: u32,
    pub cols: u32,
    pub target: HyperlinkTarget,
}

/// Where a hyperlink leads.
#[derive(Serialize, Clone, Debug)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum HyperlinkTarget {
    /// A place in this workbook. No `sheet` means the sheet the link sits on.
    Cell {
        #[serde(skip_serializing_if = "Option::is_none")]
        sheet: Option<String>,
        row: u32,
        col: u32,
    },
    /// Anything outside the workbook: an address or a file, as the file wrote it.
    Url { url: String },
}

/// The wording comes from the sheet's `comments1.xml`; the VML only has the
/// shape. The box is anchored in cells, as `[col, dx, row, dy, col, dx, row, dy]`
/// — the offsets are pixels, which is what reproduces Excel's own `Left/Top/
/// Width/Height` from its anchor (15 px in, 96 pt wide for a 14-character
/// column, and so on).
#[derive(Serialize, Clone)]
pub struct NoteCell {
    pub row: u32,
    pub col: u32,
    #[serde(skip_serializing_if = "String::is_empty")]
    pub text: String,
    /// The first run's font, which is what the note is written in.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font: Option<NoteFont>,
    pub anchor: [f64; 8],
}

/// A note's font, from the `<rPr>` on the first run of its text.
#[derive(Serialize, Clone, PartialEq, Debug)]
#[serde(rename_all = "camelCase")]
pub struct NoteFont {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub size_px: Option<f64>,
    pub bold: bool,
    pub italic: bool,
}

/// One cell's icon: the family's name and which of its marks the value takes.
#[derive(Serialize, Clone)]
pub struct IconCell {
    pub row: u32,
    pub col: u32,
    pub family: String,
    pub level: u8,
}

/// One cell's data bar: where it runs across the cell, and what it is drawn in.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct DataBarCell {
    pub row: u32,
    pub col: u32,
    pub color: String,
    /// Where the bar starts and ends, as shares of the cell's width.
    pub from: f64,
    pub to: f64,
    /// Whether the bar lies left of the axis, which flips its gradient so the
    /// dark end stays on the axis.
    pub negative: bool,
    /// The axis line's share of the cell, when Excel draws one.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axis: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axis_color: Option<String>,
}

/// One cell's runs. The position is the cell's own, because two cells spelling
/// the same text may carry different runs.
#[derive(Serialize, Clone)]
pub struct RichCell {
    pub row: u32,
    pub col: u32,
    pub runs: Vec<RichRun>,
}

/// One run of a cell's rich text.
///
/// A cell shows the concatenation of its runs, so the text is nothing new; what
/// a run adds is formatting for part of it, which is how a document makes one
/// word inside a sentence red, or bold, or a size larger.
#[derive(Serialize, Clone)]
pub struct RichRun {
    pub text: String,
    /// `#rrggbb`, or `None` when the run states no colour of its own. The two
    /// ways that happens read differently: a run with no `<rPr>` draws in the
    /// cell's colour, while one whose `<rPr>` leaves the colour out draws in
    /// the automatic ink — Excel does not inherit the cell's colour there.
    pub color: Option<String>,
    /// What the run's own `<rPr>` says. `None` when the run has none, which
    /// means the whole of the cell's font — see `RichFont`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font: Option<RichFont>,
}

/// A run's `<rPr>`: the font the run draws in, where it differs from the cell's.
///
/// The two halves of this inherit differently, and Excel settles both from its
/// own files:
///
/// - `bold`/`italic`/`strike`/`underline` are what the run *is*, and an absent
///   one means off rather than the cell's. Writing a rich cell whose first three
///   characters are bold leaves the rest of the cell's font alone and gives the
///   *other* run an `<rPr>` naming the font without `<b/>`, and that run draws
///   plain even though the cell's font is bold. `rt.xlsx` row 1 in the fixture,
///   and its row 11 (a bold cell with the run turned back off) show the same
///   thing from both sides. `Some(false)` is an rPr that spells the off out —
///   which is what a run has to say to be plain inside a bold cell it shares
///   with a bold one — and is kept apart from `None` so that an rPr saying
///   nothing at all can still be dropped.
/// - `family`/`size_px` are overrides, and stay `None` when the rPr omits them.
///   Excel writes both on every rPr it produces, so no Excel file can tell the
///   difference; inheriting is what a hand-written `<rPr><i/></rPr>` means, and
///   the alternative — the workbook default — would draw it at the wrong size.
#[derive(Serialize, Clone, Default, PartialEq, Debug)]
#[serde(rename_all = "camelCase")]
pub struct RichFont {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub size_px: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub strike: Option<bool>,
    /// `single`, `double`, or `none` for an rPr that spells the absence out;
    /// `None` means the rPr did not mention it at all.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline: Option<&'static str>,
    /// `superscript` or `subscript` for this run alone.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vert_align: Option<&'static str>,
}

impl RichFont {
    /// True when the rPr says nothing the cell would not already draw, which is
    /// what lets a restated font be dropped rather than kept.
    pub fn is_empty(&self) -> bool {
        self.family.is_none()
            && self.size_px.is_none()
            && self.bold.is_none()
            && self.italic.is_none()
            && self.strike.is_none()
            && self.underline.is_none()
            && self.vert_align.is_none()
    }
}

impl SheetLayout {
    pub fn empty() -> Self {
        Self {
            rows: 0,
            cols: 0,
            default_col_width_chars: STOCK_COL_WIDTH_CHARS,
            default_row_height_px: points_to_px(STOCK_ROW_HEIGHT_PT),
            font_family: None,
            font_size_px: points_to_font_px(STOCK_FONT_PT),
            show_grid_lines: true,
            show_headings: true,
            zoom_scale: None,
            view_top_left: None,
            frozen_rows: 0,
            frozen_cols: 0,
            split: None,
            col_widths_chars: HashMap::new(),
            row_heights_px: HashMap::new(),
            merges: Vec::new(),
            validations: Vec::new(),
            names: HashMap::new(),
            hidden_rows: Vec::new(),
            hidden_cols: Vec::new(),
            auto_filter: None,
            print_area: None,
            styles: Vec::new(),
            cell_runs: HashMap::new(),
            row_styles: HashMap::new(),
            col_styles: Vec::new(),
            drawings: Vec::new(),
            drawing_rel: None,
            legacy_rel: None,
            formulas: HashMap::new(),
            notes: Vec::new(),
            hyperlinks: Vec::new(),
            rich_cells: Vec::new(),
            data_bars: Vec::new(),
            icons: Vec::new(),
            outline: None,
            page_setup: PageSetup::default(),
        }
    }
}

/// One `<font>` entry from the styles table.
#[derive(Clone, Default)]
pub struct FontInfo {
    pub name: Option<String>,
    pub size_pt: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub strike: bool,
    /// `single` or `double`. The accounting pair draws the same two rules but
    /// across the cell rather than the text; `accounting` keeps them apart.
    pub underline: Option<&'static str>,
    pub accounting: bool,
    /// `superscript` or `subscript`; the cell's whole text draws raised or
    /// lowered at two thirds of its size.
    pub vert_align: Option<&'static str>,
    pub color: Option<String>,
}

/// The parts of a `cellXfs` entry this viewer cares about.
#[derive(Clone, Default)]
pub struct Xf {
    pub align: Align,
    pub border_id: usize,
    pub font_id: usize,
    pub fill_id: usize,
    pub num_fmt_id: u32,
    /// `xfId`: the named style in `cellStyleXfs` this format inherits from.
    pub style_id: usize,
    /// One `apply…` flag per property, kept as `None` when the file writes no
    /// such attribute — which is not the same as writing `apply…="0"`. Only the
    /// zero gives the property up to the named style; an entry that says
    /// nothing is using the ids beside it, which is how every producer that is
    /// not Excel writes its formats.
    pub apply_font: Option<bool>,
    pub apply_fill: Option<bool>,
    pub apply_border: Option<bool>,
    pub apply_number: Option<bool>,
    pub apply_align: Option<bool>,
}

/// Everything this viewer needs out of `xl/styles.xml`.
#[derive(Default)]
pub struct Styles {
    pub xfs: Vec<Xf>,
    /// `cellStyleXfs`: the workbook's named styles, which a cell format borrows
    /// the properties it does not apply from.
    pub style_xfs: Vec<Xf>,
    pub borders: Vec<Option<CellBorder>>,
    pub fonts: Vec<FontInfo>,
    /// What each `<fill>` entry paints: a flat colour, or one of Excel's 18
    /// hatch patterns (6 of the 118 corpus files use a pattern on a cell).
    pub fills: Vec<Option<FillSpec>>,
    /// Custom `numFmtId` -> format code. Built-in ids are looked up separately.
    pub num_formats: HashMap<u32, String>,
    /// The workbook's `<dxfs>`: what each conditional-format rule paints.
    pub dxfs: Vec<crate::cond::Patch>,
    /// The workbook's own indexed palette, when it writes `<indexedColors>`.
    /// Empty means the stock table in `INDEXED` applies.
    pub indexed: Vec<Option<String>>,
}
