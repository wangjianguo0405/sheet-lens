import { invoke } from "@tauri-apps/api/core";

export type CellKind = "empty" | "text" | "number" | "bool" | "date" | "error";

export interface Cell {
  kind: CellKind;
  text: string;
}

export interface SheetInfo {
  name: string;
  rows: number;
  cols: number;
  /** The tab's own colour, or null where Excel shows none. */
  tabColor?: string | null;
  /**
   * Whether the file hides the sheet. Excel draws no tab for one of these and
   * cannot put the cursor on one either, so it is left out of the strip, the
   * sheet list's reach and the search.
   */
  hidden: boolean;
  /**
   * Whether the sheet defines a print area of its own. A workbook where none
   * does opens in the ordinary view rather than under the page shading, which
   * would otherwise be drawn around a page nobody asked for.
   */
  printArea: boolean;
  /** `<sheetView tabSelected>`: the tab the file was saved on. */
  selected?: boolean;
  /**
   * `<sheetView view>`: `pageBreakPreview` or `pageLayout`, absent for the
   * ordinary view. Only the first one is drawn differently here.
   */
  view?: string | null;
  /** Where the file left the cursor, from the sheet's `<selection>`. */
  selection?: SavedSelection | null;
}

/** A cursor the file saved: its active cell and the areas selected. */
export interface SavedSelection {
  /** Zero-based `[row, col]`. */
  active: [number, number];
  /**
   * `sqref` split into rectangles. A whole-row or whole-column selection has
   * no cell reference to parse and is left out; the active cell still lands.
   */
  areas: Block[];
}

export interface WorkbookInfo {
  path: string;
  fileName: string;
  sheets: SheetInfo[];
  /** The theme's ten base colours, in the order the palette grid shows them. */
  themeColors: string[];
}

export interface SearchHit {
  sheet: string;
  row: number;
  col: number;
  text: string;
}

export interface SearchOptions {
  caseSensitive: boolean;
  wholeCell: boolean;
  /** Whether `query` is a pattern rather than a piece of text. */
  regex: boolean;
}

/** Names one sheet of one workbook, plus the key its caches are filed under. */
export interface SheetRef {
  path: string;
  sheet: string;
  /** `sheetIdentity(path, sheet)`, cached so a sheet switch is one comparison. */
  key: string;
}

export interface BorderEdge {
  /**
   * The file's own line style, kept apart because Excel draws thirteen
   * different patterns: hair (1 on 1 off), dotted (2/2), dashed (3/1),
   * dashDot (9,3,3,3), dashDotDot, and their medium (2 px) forms.
   */
  line:
    | "solid"
    | "double"
    | "hair"
    | "dotted"
    | "dashed"
    | "dashDot"
    | "dashDotDot"
    | "slantDashDot"
    | "mediumDashed"
    | "mediumDashDot"
    | "mediumDashDotDot";
  width: number;
  /** Excel's border precedence — the heavier of two shared edges wins. */
  rank: number;
  color: string | null;
}

export interface CellBorder {
  top: BorderEdge | null;
  right: BorderEdge | null;
  bottom: BorderEdge | null;
  left: BorderEdge | null;
  /**
   * Excel's one diagonal rule. The style lives in `<diagonal>`; the two flags
   * say which corners it joins, and both may be set — that is the crossing pair.
   */
  diagonal?: BorderEdge | null;
  diagonalUp?: boolean;
  diagonalDown?: boolean;
}

export interface CellStyle {
  /**
   * `centerContinuous` is Excel's Center Across Selection, which the grid draws
   * as one block over the run of cells carrying it — not centred in one cell.
   */
  horizontal: "left" | "center" | "centerContinuous" | "right" | "justify" | "distributed" | null;
  vertical: "top" | "middle" | "bottom" | null;
  /** Indent levels; one is three spaces of the cell's font (ECMA-376 §18.8.1). */
  indent: number;
  wrap: boolean;
  /** Excel's shrink-to-fit: the font is scaled down until the cell's line fits. */
  shrink: boolean;
  /**
   * Degrees turned counter-clockwise, from `<alignment textRotation>`; absent
   * for the cell that draws flat, which is nearly every cell.
   */
  rotation?: number;
  /** `textRotation="255"`: characters one below the next, each upright. */
  stacked?: boolean;
  /** `readingOrder="2"`: the cell's text is laid out right-to-left. */
  readingOrder?: 1 | 2;
  bold: boolean;
  italic: boolean;
  strike: boolean;
  /** `single` or `double`; null when the font carries no underline. */
  underline: "single" | "double" | null;
  /**
   * The accounting pair draws its rule across the whole cell rather than under
   * the text, a little lower. Measured off `CopyPicture` (`fonts-deco.xlsx`).
   */
  underlineAccounting?: boolean;
  /**
   * `<justifyLastLine="0"/>` on a distributed cell. Absent is the usual case
   * and means Excel stretches the last line too.
   */
  justifyLastLine?: boolean | null;
  /** Set when the cell's font draws raised or lowered (sup/subscript). */
  vertAlign?: "superscript" | "subscript" | null;
  /** Set only when the cell's font differs from the workbook default. */
  sizePx: number | null;
  /** Likewise, and it is what an `indent` is measured in. */
  family: string | null;
  color: string | null;
  /** The cell's background, from a solid fill. */
  fill: string | null;
  /** A hatch pattern in place of a flat background; a cell has one or the other. */
  pattern?: CellPattern | null;
  border: CellBorder | null;
}

/**
 * One of Excel's 18 hatch patterns. `kind` is the file's own `patternType`
 * name; the 8×8 masks live in the renderer.
 */
export interface CellPattern {
  kind: string;
  /** The hatch colour (`<fgColor>`). */
  fg: string;
  /** The ground under it (`<bgColor>`). */
  bg: string;
}

export interface MergeRect {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

/** A rectangle of cells, as the backend reports one back. */
export interface Block {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

/**
 * One run of a cell's rich text.
 *
 * A cell shows the concatenation of its runs, so the text says nothing new; what
 * a run adds is formatting for part of it, which is how a document makes one word
 * inside a sentence red, or bold, or a size larger.
 */
export interface RichRun {
  text: string;
  /**
   * `#rrggbb`, or null when the run states no colour of its own. A run with no
   * `rPr` then takes the cell's colour; one whose `rPr` leaves the colour out
   * takes the default ink instead — see `paintText`.
   */
  color: string | null;
  /** The run's own `<rPr>`, or absent when it has none — see `RichFont`. */
  font?: RichFont | null;
}

/**
 * What a run's `<rPr>` says, where it differs from the cell's font.
 *
 * The two halves inherit differently, and the parser settles both from Excel's
 * own files: `bold`, `italic`, `strike` and `underline` are what the run *is*, so
 * an absent one means off rather than "the cell's"; `family` and `sizePx` are
 * overrides that the cell's font fills in when the rPr omits them.
 */
export interface RichFont {
  family?: string | null;
  sizePx?: number | null;
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  /** `single`, `double`, or `none` for an rPr that spells the absence out. */
  underline?: "single" | "double" | "none" | null;
  /** The run draws raised or lowered at two thirds of its size. */
  vertAlign?: "superscript" | "subscript" | null;
}

/**
 * One cell's runs. Keyed by cell rather than by text: two cells can spell the
 * same text with different runs — a breadcrumb whose current page is red — and
 * the text alone cannot tell them apart.
 */
export interface RichCell {
  row: number;
  col: number;
  runs: RichRun[];
}

/** One cell's data bar: where it runs across the cell, and what it is drawn in. */
export interface DataBarCell {
  row: number;
  col: number;
  color: string;
  /** Where the bar starts and ends, as shares of the cell's width. */
  from: number;
  to: number;
  /** Whether the bar lies left of the axis; its dark end stays on the axis. */
  negative: boolean;
  /** The axis line's share of the cell, when Excel draws one. */
  axis?: number | null;
  axisColor?: string | null;
}

/** One cell's conditional icon: the family and the level drawn. */
export interface IconCell {
  row: number;
  col: number;
  family: string;
  level: number;
}

export interface AutoFilter {
  /** Sheet row holding the filter buttons. */
  row: number;
  col: number;
  /** Counts every row in the range, including the header row. */
  rows: number;
  cols: number;
  /** Absolute column index -> values the file already filters on. */
  applied: Record<string, string[]>;
  /**
   * Columns filtered by a condition (`<customFilters>`, e.g. "> 20") rather than
   * by a value list. The rows they hide are the file's own; this only tells the
   * filter button to draw Excel's funnel.
   */
  custom: number[];
  /**
   * Columns the file hides the drop-down on (`showButton="0"`), absolute. Excel
   * writes one per column a merged header covers, so the region carries a
   * single button at its right edge.
   */
  hiddenButtons?: number[];
}

/** One row's place in Excel's outline. */
export interface OutlineRow {
  row: number;
  /** 1-based; 0 is outside any group. */
  level: number;
  /** Set on the summary row of a closed group. */
  collapsed: boolean;
}

/** One `<col>` run's place in Excel's outline, in the file's own terms. */
export interface OutlineCol {
  from: number;
  to: number;
  level: number;
  collapsed: boolean;
}

export interface OutlineData {
  rows: OutlineRow[];
  cols: OutlineCol[];
  /** Where a group's summary line sits; Excel's default is below and right. */
  summaryBelow: boolean;
  summaryRight: boolean;
}

export interface DataValidation {
  /** The cells the rule governs; `sqref` may name several blocks. */
  ranges: MergeRect[];
  /** `list`, `whole`, `decimal`, `date`, `time`, `textLength`, `custom`, `none`. */
  kind: string;
  /** The rule as written: a quoted list (`"a,b"`), a range, or an expression. */
  formula1?: string | null;
  formula2?: string | null;
  allowBlank: boolean;
  /** The file's `showDropDown` is inverted: true hides the in-cell dropdown. */
  hideDropdown: boolean;
  showInput: boolean;
  showError: boolean;
  promptTitle?: string | null;
  prompt?: string | null;
  errorTitle?: string | null;
  error?: string | null;
}

export interface ColumnStyle {
  from: number;
  to: number;
  style: number;
}

export interface ShapeStop {
  /** 0 to 1 across the shape. */
  pos: number;
  color: string;
  alpha: number;
}

export interface ShapeFill {
  /** A solid colour, or a gradient's first stop. */
  color: string;
  /** Excel's `<a:alpha>`; 1 is opaque. */
  alpha: number;
  /** The stops of a gradient, in order. Empty for a solid fill. */
  stops: ShapeStop[];
  /** A linear gradient's direction in degrees, clockwise from pointing right. */
  angle: number;
  /** A hatch pattern (`<a:pattFill>`), when that is what filled the shape. */
  pattern?: ShapePattern | null;
  /** A radial gradient (`<a:gradFill><a:path>`), when it has a focus. */
  radial?: ShapeRadial | null;
}

/**
 * `<a:path path="circle|rect|shape">` with its `fillToRect`. Measured off
 * Excel: `circle` is a circle through the box's corners, `rect`/`shape` reach
 * the last stop at its edges.
 */
export interface ShapeRadial {
  /** `circle`, `rect` or `shape`. */
  kind: string;
  /** `fillToRect` insets as fractions — left, top, right, bottom. */
  focus: [number, number, number, number];
}

/** One of DrawingML's 54 preset patterns; the 8×8 masks live in the renderer. */
export interface ShapePattern {
  /** The `prst` value, e.g. `ltUpDiag`. */
  kind: string;
  /** The hatch colour, or null for Excel's automatic black. */
  fg?: string | null;
  /** The ground under it, or null for Excel's automatic white. */
  bg?: string | null;
}

/** An arrowhead at one end of a line. */
export interface ShapeArrow {
  /** `triangle`, `stealth`, `diamond`, `oval` or `arrow`. */
  kind: string;
  width: "sm" | "med" | "lg";
  length: "sm" | "med" | "lg";
}

/** One `pt` of a custom geometry: a number or a guide name, as written. */
export type CustomPoint = [string, string];

export interface ShapeCustomCommand {
  kind: "moveTo" | "lnTo" | "cubicBezTo" | "quadBezTo" | "arcTo" | "close";
  points: CustomPoint[];
  /** `arcTo`'s `wR hR stAng swAng`. */
  arc?: [string, string, string, string] | null;
}

export interface ShapeCustomPath {
  /** The path's own coordinate space, scaled onto the shape's box. */
  w: number;
  h: number;
  /** `none` means no fill; absent means `norm`. */
  fill?: string | null;
  /** Absent means stroked. */
  stroke?: boolean | null;
  commands: ShapeCustomCommand[];
}

/** A shape that carries its own geometry rather than naming a preset. */
export interface ShapeCustom {
  guides: { name: string; formula: string }[];
  paths: ShapeCustomPath[];
}

export interface ShapeStroke {
  color: string;
  alpha: number;
  /** Already in pixels. */
  width: number;
  /** The file's own preset name, e.g. `lgDash`; the renderer maps it to a dash array. */
  dash: string | null;
  head: ShapeArrow | null;
  tail: ShapeArrow | null;
  /** `miter` when the file names none; `round` and `bevel` are its other two. */
  join?: "miter" | "round" | "bevel" | null;
  /** A miter join's limit as a multiple of the line width; Excel's default is 8. */
  miterLimit?: number | null;
}

export interface ShapeRun {
  text: string;
  bold: boolean;
  italic: boolean;
  /**
   * The face the run's own `<a:latin typeface>` names, theme slots already
   * resolved. Absent when it names none and inherits the shape's.
   */
  family?: string | null;
  /** The face's classification, for choosing a fallback when it is missing. */
  panose?: string | null;
  charset?: number | null;
  pitch?: number | null;
  /** The east asian and complex-script faces named beside the latin one. */
  ea?: string | null;
  cs?: string | null;
}

export interface ShapeText {
  /** Paragraphs of runs; kept apart so the renderer can lay out lines. */
  paras: ShapeRun[][];
  sizePt: number;
  color: string;
  align: "left" | "center" | "right";
  /** One alignment per paragraph, when they are not all `align`. */
  aligns?: ("left" | "center" | "right")[];
  valign: "top" | "middle" | "bottom";
  /** Excel's `wrap="none"` lets text spill past the shape, like an unstyled cell. */
  wrap: boolean;
  /** `lIns`, `tIns`, `rIns`, `bIns` in pixels. */
  insets: [number, number, number, number];
  /** The face the shape's own `defRPr` names, which its runs inherit. */
  family?: string | null;
  /** That face's classification, for runs that name none of their own. */
  panose?: string | null;
  charset?: number | null;
  pitch?: number | null;
  /** The east asian and complex-script faces named beside the latin one. */
  ea?: string | null;
  cs?: string | null;
  /** One flag per paragraph: right-to-left base direction. Absent when none is. */
  rtl?: boolean[];
  /** `bodyPr/@vert`: how Excel stacks or turns the text. Absent when horizontal. */
  vert?: ShapeTextVert | null;
  /** Per paragraph: `a:lnSpc`, absent when a paragraph names none. */
  lineSpacing?: (ShapeLineSpacing | null)[];
}

/** A paragraph's `a:lnSpc`: a multiple of the single-line height, or exact points. */
export type ShapeLineSpacing =
  { kind: "percent"; value: number } | { kind: "points"; value: number };

/** The text directions DrawingML names; `horz` reads as absent. */
export type ShapeTextVert =
  "vert" | "vert270" | "wordArtVert" | "wordArtVertRtl" | "eaVert" | "mongolianVert";

/**
 * A shape, picture or connector the sheet floats above its cells.
 *
 * Each corner is a *cell plus pixels into that cell* rather than an absolute
 * offset, so the renderer can resolve it against the grid's own column widths —
 * which is what keeps shapes in place once a filter hides rows.
 */
export interface ShapeGroup {
  fromCol: number;
  fromX: number;
  fromRow: number;
  fromY: number;
  toCol: number;
  toX: number;
  toRow: number;
  toY: number;
  /**
   * The group's box when its anchor states the size outright (`oneCellAnchor`,
   * `absoluteAnchor`), in pixels. Excel draws the group at that size whatever
   * the columns under it measure; deriving it from `to` ties it to the
   * parser's approximate column widths.
   */
  anchorSize?: [number, number] | null;
  /** The shape's box as a fraction of the group's box. */
  fx: number;
  fy: number;
  fw: number;
  fh: number;
}

export interface Shape {
  /** The preset geometry name, `picture`, or `frame` for a chart we do not draw. */
  kind: string;
  fromCol: number;
  fromX: number;
  fromRow: number;
  fromY: number;
  toCol: number;
  toX: number;
  toRow: number;
  toY: number;
  /**
   * The box a sized anchor (`oneCellAnchor`, `absoluteAnchor`) states outright,
   * in pixels. Excel draws the shape at this size whatever the columns under it
   * are; deriving it from `to` instead ties it to column widths, which the
   * parser only approximates and the renderer measures in the browser.
   */
  size?: [number, number] | null;
  /** Degrees clockwise. */
  rot: number;
  flipH: boolean;
  flipV: boolean;
  fill: ShapeFill | null;
  line: ShapeStroke | null;
  text: ShapeText | null;
  /** Pictures only: the media part inside the workbook, e.g. `xl/media/image3.png`. */
  media: string | null;
  /** Pictures only: the part of the image cut away, as [left, top, right, bottom] fractions. */
  crop?: [number, number, number, number];
  /**
   * Set when the shape sits inside a group. The group's box is given in cells —
   * so it follows the grid — and the shape's own box is a fraction of it, which
   * keeps a group exact without the parser's approximate column widths.
   */
  group?: ShapeGroup;
  /** Preset adjustments (`adj1`…), as fractions of the shape. Callouts use these. */
  adjust: number[];
  /** Set when the file carries its own geometry instead of naming a preset. */
  custom?: ShapeCustom | null;
}

/** A `state="split"` pane saved in the file; positions in 1/20 pt. */
export interface SplitPane {
  xTwips: number;
  yTwips: number;
  /** `topLeftCell`: the bottom-right pane's first visible cell. */
  topLeft?: [number, number];
}

export interface SheetLayout {
  /**
   * The sheet's real extent. calamine's range covers only cells that hold a
   * value, so it drops columns kept alive by styling or a merge.
   */
  rows: number;
  cols: number;
  /**
   * Column widths in the file's own unit — a multiple of the workbook font's
   * maximum digit width — not in pixels. Only the renderer can measure that
   * font, so the conversion happens there; see `charsToPx`.
   */
  defaultColWidthChars: number;
  defaultRowHeightPx: number;
  /** The workbook's default font, so text renders at the file's own scale. */
  fontFamily: string | null;
  fontSizePx: number;
  /** Excel's View > Gridlines setting. */
  showGridLines: boolean;
  /** Excel's View > Headings setting: row numbers and column letters. */
  showHeadings: boolean;
  /** The zoom the sheet is left at, in percent (`<sheetView zoomScale>`). */
  zoomScale?: number;
  /** The first cell of the scrolling view, as `[row, col]`. */
  viewTopLeft?: [number, number];
  /** Rows and columns the sheet view freezes at the top and left. */
  frozenRows: number;
  frozenCols: number;
  /**
   * The file's own View > Split (ECMA-376 §18.3.1.66, `state="split"`). Its
   * offsets are in 1/20 pt — positions, not frozen counts — so the renderer
   * converts them once it has measured the columns.
   */
  split?: SplitPane | null;
  /** Column index -> width in characters, for columns the file sized explicitly. */
  colWidthsChars: Record<string, number>;
  /** Row index -> height in pixels, for rows the file sized explicitly. */
  rowHeightsPx: Record<string, number>;
  merges: MergeRect[];
  /** Data-validation rules: what a cell accepts, and what Excel offers for it. */
  validations: DataValidation[];
  /**
   * The workbook's defined names this sheet can see, name -> formula. A list
   * validation may name one (`対象` -> `LIST!$H$2:$H$23`) instead of spelling
   * out the range.
   */
  names?: Record<string, string>;
  /**
   * Rows and columns the file hides. Excel draws none of them and skips the
   * number, so the gap is the only sign it gives.
   */
  hiddenRows: number[];
  hiddenCols: number[];
  /**
   * Excel's outline groups. The file records a level per detail line and a
   * `collapsed` flag on the summary line rather than a group as a range; see
   * `outline.ts` for how the bands are rebuilt.
   */
  outline?: OutlineData | null;
  autoFilter: AutoFilter | null;
  /** `_xlnm.Print_Area`; Excel shades everything outside it. */
  printArea: MergeRect | null;
  /**
   * The distinct styles in use. Cells index into this — repeating a whole
   * style object per cell made one sheet's payload 4.6 MB.
   */
  styles: CellStyle[];
  /**
   * Per row, runs of consecutive columns sharing one style, as
   * `[fromCol, toCol, styleIndex]`. One entry per cell cost 110k entries on a
   * single sheet; runs collapse a filled row into one.
   */
  cellRuns: Record<string, [number, number, number][]>;
  /** Rows whose unstyled cells inherit a default style. */
  rowStyles: Record<string, number>;
  /** Column runs whose unstyled cells inherit a default style. */
  colStyles: ColumnStyle[];
  /**
   * The shapes and pictures the sheet floats above its cells, in the order Excel
   * draws them — later ones sit on top.
   */
  drawings: Shape[];
  /**
   * Cells split into runs of their own, each with its own colour or font. Sparse
   * by nature: only cells that really format part of their text appear, and two
   * cells spelling the same text may carry different runs.
   */
  richCells: RichCell[];
  /** Cells a data-bar rule draws in, with the share of the cell each fills. */
  dataBars: DataBarCell[];
  /** Cells an icon-set rule marks, with the level each takes. */
  icons: IconCell[];
  /** Cells carrying a note; Excel marks each with a red corner triangle. */
  notes?: NoteCell[];
  /** Cells that jump somewhere when clicked, from the sheet's `<hyperlinks>`. */
  hyperlinks?: SheetHyperlink[];
  /** The paper the sheet prints on, and where Excel breaks it into pages. */
  pageSetup: PageSetup;
}

/** A cell, or a range, that jumps somewhere when clicked. */
export interface SheetHyperlink {
  row: number;
  col: number;
  rows: number;
  cols: number;
  target: HyperlinkTarget;
}

/** Where a hyperlink leads. */
export type HyperlinkTarget =
  { kind: "cell"; sheet?: string | null; row: number; col: number } | { kind: "url"; url: string };

/**
 * How a sheet is laid out for printing. Everything here is the file's own
 * answer; the defaults are ECMA-376's, for the files that say nothing.
 */
export interface PageSetup {
  /** `ST_PaperSize`; 9 is A4, 1 is Letter. */
  paperSize: number;
  landscape: boolean;
  /** Percent, 10–400. Ignored when `fitToPage` is set. */
  scale: number;
  /** The sheet is scaled to fit a page count rather than printed at `scale`. */
  fitToPage: boolean;
  /** Pages the fit may use; 0 means automatic. */
  fitToWidth: number;
  fitToHeight: number;
  /** `true` numbers pages across before down. */
  pageOrderOverThenDown: boolean;
  margins: PageMargins;
  printOptions: PrintOptions;
  /** Sheet rows and columns a manual break falls *after*, zero-based. */
  rowBreaks: number[];
  colBreaks: number[];
  /** `_xlnm.Print_Titles`, zero-based inclusive bounds. */
  printTitles?: PrintTitles | null;
  /** DPI the sheet was last laid out for, from the stored printer settings. */
  printDpi?: number;
}

/** Page margins in inches, as `<pageMargins>` writes them. */
export interface PageMargins {
  left: number;
  right: number;
  top: number;
  bottom: number;
  header: number;
  footer: number;
}

/** What a page carries besides the cells themselves. */
export interface PrintOptions {
  horizontalCentered: boolean;
  verticalCentered: boolean;
  headings: boolean;
  gridLines: boolean;
}

/** Rows and columns repeated on every page. */
export interface PrintTitles {
  rows?: [number, number] | null;
  cols?: [number, number] | null;
}

/**
 * One cell's note: where the mark goes, where hovering shows the box, and what
 * it says.
 */
export interface NoteCell {
  row: number;
  col: number;
  text?: string;
  font?: NoteFont | null;
  /**
   * The box, anchored in cells as `[col, dx, row, dy, col, dx, row, dy]` — the
   * offsets are pixels, which is what reproduces Excel's own geometry.
   */
  anchor: [number, number, number, number, number, number, number, number];
}

/** A note's font, from the first run of its text. */
export interface NoteFont {
  family?: string | null;
  sizePx?: number | null;
  bold: boolean;
  italic: boolean;
}

export interface ValueCount {
  value: string;
  count: number;
}

export interface FilterCriterion {
  col: number;
  values: string[];
}

/** The rows and criteria a filter affects. */
export interface FilterScope {
  /** Data rows only — the header row is excluded. */
  firstRow: number;
  lastRow: number;
  /** Every filter the sheet has on, the column's own included. */
  criteria: FilterCriterion[];
}

/** One column's value-list query, over the rows the other filters leave. */
export interface FilterQuery extends FilterScope {
  col: number;
  /** The search typed into the value list, before trimming. */
  query: string;
}

export function openWorkbook(path: string): Promise<WorkbookInfo> {
  return invoke<WorkbookInfo>("open_workbook", { path });
}

/**
 * How this reader writes a short date, as a format pattern: `yyyy/m/d` on a
 * Japanese Windows, `m/d/yyyy` on an American one.
 *
 * Excel's built-in short-date formats (14 and 22) carry no code of their own —
 * it fills them in from the machine, so the same cell reads `2026/10/26` in
 * Tokyo and `10/26/2026` in New York. The workbook cannot say which, and the
 * parser cannot ask, so the pattern is taken from the reader's own locale here
 * and handed over once at startup.
 *
 * The field widths are the ones a short date uses: a four-digit year, and month
 * and day without a leading zero. Only the order and the separators come from
 * `Intl`, which is what actually differs between locales.
 */
export function shortDatePattern(): string {
  const parts = new Intl.DateTimeFormat(undefined, {
    year: "numeric",
    month: "numeric",
    day: "numeric",
  }).formatToParts(new Date(2026, 9, 26));
  return parts
    .map((part) =>
      part.type === "year"
        ? "yyyy"
        : part.type === "month"
          ? "m"
          : part.type === "day"
            ? "d"
            : part.value,
    )
    .join("");
}

/** Tells the parser how this reader writes a short date; once, before any sheet. */
export function tellShortDate(pattern: string): Promise<void> {
  return invoke("set_short_date", { pattern });
}

/**
 * The reader's own locale tag, for the built-in date ids 27–36 and 50–58.
 *
 * Those ids carry no code in the file, and each language's Excel reads them
 * its own way — id 56 is `m"月"d"日"` to a Japanese Excel but a time format to
 * a Chinese one. The workbook cannot say which meaning it meant, so the parser
 * follows the reader's language, the same way Excel does.
 */
export function readerLocale(): string {
  return new Intl.DateTimeFormat().resolvedOptions().locale;
}

/** Tells the parser which language's table to read those ids with; once. */
export function tellReaderLocale(tag: string): Promise<void> {
  return invoke("set_reader_locale", { tag });
}

export function getCells(sheetRef: SheetRef, block: Block): Promise<Cell[][]> {
  return invoke<Cell[][]>("get_cells", {
    path: sheetRef.path,
    sheet: sheetRef.sheet,
    row: block.row,
    col: block.col,
    rows: block.rows,
    cols: block.cols,
  });
}

/** A separator no path and no sheet name can hold, so a key can be split on it. */
export const SEP = "\u0000";

/**
 * Names one sheet of one workbook.
 *
 * A sheet name alone does not say which workbook it belongs to, so anything
 * that remembers something about a sheet has to carry the workbook too. A name
 * alone is what let a second file read the first one's cells.
 */
export const sheetIdentity = (path: string, sheet: string) => `${path}${SEP}${sheet}`;

/** The `SheetRef` for a workbook path and sheet name. */
export function sheetRefOf(path: string, sheet: string): SheetRef {
  return { path, sheet, key: sheetIdentity(path, sheet) };
}

/** The key one block of cells is held under, and the prefix that claims a sheet's. */
export const blockPrefix = (path: string, sheet: string) => `${sheetIdentity(path, sheet)}${SEP}`;

/**
 * Excel's current region around a cell: the block that can be reached from it
 * without crossing a wholly blank row or column.
 */
export function currentRegion(sheetRef: SheetRef, at: CellPos): Promise<Block> {
  return invoke<Block>("current_region", {
    path: sheetRef.path,
    sheet: sheetRef.sheet,
    row: at.row,
    col: at.col,
  });
}

/** One cell on the sheet, in zero-based coordinates. */
export interface CellPos {
  row: number;
  col: number;
}

/**
 * Where Ctrl+arrow lands: the far end of the run of filled cells in that
 * direction, or the nearest filled cell when the one it starts from is blank.
 * `null` is nothing ahead at all — the grid answers that with the sheet's own
 * edge, which the backend has no view of.
 */
export function edgeCell(
  sheetRef: SheetRef,
  at: CellPos,
  dir: "up" | "down" | "left" | "right",
): Promise<CellPos | null> {
  return invoke<CellPos | null>("edge_cell", {
    path: sheetRef.path,
    sheet: sheetRef.sheet,
    row: at.row,
    col: at.col,
    dir,
  });
}

export function searchWorkbook(
  sheetRef: SheetRef,
  query: string,
  scope: "sheet" | "workbook",
  options: SearchOptions,
): Promise<SearchHit[]> {
  return invoke<SearchHit[]>("search_workbook", {
    path: sheetRef.path,
    query,
    sheet: scope === "sheet" ? sheetRef.sheet : null,
    caseSensitive: options.caseSensitive,
    wholeCell: options.wholeCell,
    regex: options.regex,
  });
}

export function sheetLayout(sheetRef: SheetRef): Promise<SheetLayout> {
  return invoke<SheetLayout>("sheet_layout", { path: sheetRef.path, sheet: sheetRef.sheet });
}

/**
 * Distinct values in one column, counted over the rows the other columns'
 * filters leave visible — Excel's drop-down list. `criteria` is every active
 * filter; the backend drops the one on `col` itself.
 */
export function columnValues(sheetRef: SheetRef, filter: FilterQuery): Promise<ValueCount[]> {
  return invoke<ValueCount[]>("column_values", {
    path: sheetRef.path,
    sheet: sheetRef.sheet,
    col: filter.col,
    firstRow: filter.firstRow,
    lastRow: filter.lastRow,
    criteria: filter.criteria,
    query: filter.query.trim() || null,
  });
}

/** Sheet row indices that satisfy every criterion, in ascending order. */
export function filteredRows(sheetRef: SheetRef, scope: FilterScope): Promise<number[]> {
  return invoke<number[]>("filter_rows", {
    path: sheetRef.path,
    sheet: sheetRef.sheet,
    firstRow: scope.firstRow,
    lastRow: scope.lastRow,
    criteria: scope.criteria,
  });
}

export function closeWorkbook(path: string): Promise<void> {
  return invoke<void>("close_workbook", { path });
}

/** One embedded image: the type its bytes are, and the bytes as base64. */
export interface MediaImage {
  mime: string;
  data: string;
}

/**
 * The embedded images a sheet refers to, keyed by part.
 *
 * Asked for in one call per sheet: a design document's sheet can float fifty
 * screenshots, and one call per picture meant fifty archive reads and fifty
 * round trips. Parts the workbook does not hold come back missing; so do parts
 * that are not an image the browser can draw.
 */
export function readMedia(path: string, parts: string[]): Promise<Record<string, MediaImage>> {
  return invoke<Record<string, MediaImage>>("read_media", { path, parts });
}
