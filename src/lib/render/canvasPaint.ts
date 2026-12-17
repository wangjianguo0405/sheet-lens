/**
 * The canvas painter.
 *
 * It is a pair of pure functions over a plain view model — nothing here reads
 * React state or the DOM — and it is split in two on purpose:
 *
 *   `paintBase`    everything that depends on the scroll position, the zoom,
 *                  the size, and the data: the page and print-area shading,
 *                  gridlines, cell fills, borders, text, merges, and the
 *                  gutter bands behind the row numbers and column letters.
 *   `paintOverlay` the selection, and the gutter labels with their tint.
 *
 * The split is what makes a click cheap. Changing the selected cell repaints
 * only the overlay, leaving the whole cell layer — every string in it — alone.
 * That is the reason this renderer exists at all: the DOM version rebuilt about
 * a thousand elements to move the selection by one cell.
 *
 * `paintBase` deliberately does NOT read the selection. An outlined cell loses
 * its right and bottom gridlines in the DOM renderer, and reproducing that here
 * would make the cell layer depend on the selection and defeat the split, so the
 * gridlines are drawn as usual and the ring is left to land where it lands. It
 * lands on the border, because `ring` and `paintEdges` share one convention —
 * which is the case these files are full of. Where a sheet shows gridlines
 * instead, the rule under the ring's right and bottom sides stays visible one
 * pixel inside it.
 *
 * Every line is drawn in the sheet's own pixel space, on the boundary it
 * belongs to and extending away from the cell. Two cells sharing an edge
 * therefore compute the same `heavier()` winner, draw it on the same pixels,
 * and the later of the two simply paints over the earlier — one line per shared
 * edge, with none of the DOM renderer's one-pixel bleed.
 */

import type { BorderEdge, Cell, CellPos, CellStyle, MergeRect } from "@/lib/data/excel";
import { ICON_INSET, ICON_SIZE, paintConditionalIcon } from "@/lib/render/condIcons";
import type { Point } from "@/lib/core/geometry";
import type { GridView, PaintStats } from "@/lib/render/gridView";
import {
  FILTER_HEADER_PAD_RIGHT,
  GUTTER_FONT_PX,
  NOTE_MARK,
  fill,
  fillCount,
  line,
  lighten,
  originX,
  originY,
  setPaintScale,
} from "@/lib/render/paintPrimitives";
import { paintPattern } from "@/lib/render/canvasPatterns";
import { paintText } from "@/lib/render/canvasTextPaint";
import {
  fillBlock,
  paintPageBreaks,
  paintPageNumbers,
  paintPrintArea,
  printRect,
  type PageRect,
} from "@/lib/render/canvasPaging";
import { cellFont, pads } from "@/lib/render/canvasTextPaint";
import { columnLabel } from "@/lib/core/column";
import {
  groupButtonBox,
  groupOpen,
  OUTLINE_BUTTON_BORDER,
  OUTLINE_BUTTON_FACE,
  OUTLINE_BUTTON_INK,
  OUTLINE_CAP,
  OUTLINE_LINE_COLOR,
  OUTLINE_LINE_W,
  colLevelButtonRect,
  rowLevelButtonRect,
  stripLine,
  type OutlineGroup,
} from "@/lib/model/outline";
import {
  ACCENT_INK,
  BLOCK_COLS,
  BLOCK_ROWS,
  CELL_PAD_LEFT,
  COL_HEADER_H,
  FILTERED_INK,
  FOCUS_WASH,
  GUTTER_TINT,
  OUTSIDE_PRINT,
  RING_W,
  SELECTION_WASH,
  horizontalOf,
  resolvedEdges,
  cellKey,
  spanAt,
} from "@/lib/core/gridMetrics";
import {
  activeArea,
  areasOf,
  selectionAnchor,
  selectionBandCovers,
  selectionBandCrosses,
  selectionCovers,
  type Selection,
} from "@/lib/model/selection";
import { cellFontStack, flatText, fontString, textWidth } from "@/lib/render/canvasText";

/** One visible row: its sheet row, and the display index its offset comes from. */
interface ShownRow {
  sheetRow: number;
  display: number;
}

/** The room a filter header reserves for its button, so the text keeps clear. */
/**
 * The dash pattern Excel draws for each of its border styles, in sheet pixels.
 *
 * Counted off a 1:1 `CopyPicture` of `border-styles.xlsx` at 96 dpi: hair is
 * 1 on / 1 off, dotted 2/2, dashed 3/1, dashDot 9 on 3 off 3 on 3 off, and the
 * medium forms double the thickness but keep the same runs. `slantDashDot` is
 * drawn with slanted dash ends, which a canvas dash array cannot express; its
 * runs stand in for it.
 */
const BORDER_DASH: Partial<Record<BorderEdge["line"], number[]>> = {
  hair: [1, 1],
  dotted: [2, 2],
  dashed: [3, 1],
  dashDot: [9, 3, 3, 3],
  dashDotDot: [9, 3, 3, 3, 3, 3],
  slantDashDot: [9, 3, 3, 3],
  mediumDashed: [9, 3],
  mediumDashDot: [9, 3, 3, 3],
  mediumDashDotDot: [9, 3, 3, 3, 3, 3],
};

function borderDash(line: BorderEdge["line"]): number[] {
  return BORDER_DASH[line] ?? [];
}

/**
 * A border edge in whatever style the file asked for. Dashes and dots have to
 * be stroked — a dash pattern cannot be faked with rectangles — and `double`,
 * which canvas has no primitive for, is drawn as the two parallel strokes CSS
 * would.
 */
function strokeEdge(
  ctx: CanvasRenderingContext2D,
  edge: BorderEdge,
  orientation: "h" | "v",
  x: number,
  y: number,
  length: number,
  fallback: string,
  zoom: number,
  phase = 0,
): void {
  const color = edge.color ?? fallback;
  /**
   * Excel keeps a border's thickness and dash rhythm in screen pixels however
   * far the sheet is zoomed — only the cell grows (measured at 400%: thin 1px,
   * dashed still 3 on / 1 off, double still 1+1+1). The canvas transform
   * scales by the zoom, so divide it back out; `phase` stays in sheet pixels.
   */
  const ink = Math.max(1, edge.width);
  const w = ink / zoom;

  if (edge.line === "solid") {
    if (orientation === "h") line(ctx, x, y, length, w, color);
    else line(ctx, x, y, w, length, color);
    return;
  }
  if (edge.line === "double") {
    // Two strokes of a third the width, with a third of a gap between them.
    const partInk = Math.max(1, ink / 3);
    const part = partInk / zoom;
    const offset = (ink - partInk) / zoom;
    if (orientation === "h") {
      line(ctx, x, y, length, part, color);
      line(ctx, x, y + offset, length, part, color);
    } else {
      line(ctx, x, y, part, length, color);
      line(ctx, x + offset, y, part, length, color);
    }
    return;
  }

  ctx.save();
  ctx.strokeStyle = color;
  ctx.lineWidth = w;
  ctx.lineCap = "butt";
  ctx.setLineDash(borderDash(edge.line).map((n) => n / zoom));
  /**
   * Snap the stroke to the device pixel grid, as `fill` does for solid rules:
   * a 1px rule sitting on half a device pixel renders as two faint rows instead
   * of one crisp one once the zoom is fractional (85%, 125%).
   */
  const scale = ctx.getTransform().a || 1;
  const snap = (v: number) => Math.round(v * scale) / scale;
  ctx.beginPath();
  if (orientation === "h") {
    const x0 = snap(x);
    const y0 = snap(y) + w / 2;
    ctx.moveTo(x0, y0);
    ctx.lineTo(snap(x + length), y0);
    // Each cell strokes its own side; without carrying the pattern's phase from
    // the sheet's origin, every cell restarts it and two dashes that meet at a
    // cell edge read as one double-width dot. The anchor is snapped to a device
    // pixel so the dashes themselves stay crisp at a fractional zoom.
    ctx.lineDashOffset = snap(x - phase) - x0;
  } else {
    const y0 = snap(y);
    const x0 = snap(x) + w / 2;
    ctx.moveTo(x0, y0);
    ctx.lineTo(x0, snap(y + length));
    ctx.lineDashOffset = snap(y - phase) - y0;
  }
  ctx.stroke();
  ctx.restore();
}

/**
 * A cell's diagonal rule, corner to corner inside the cell. Excel keeps one
 * style for the pair and two flags for the direction, so both set means two
 * crossing lines. Off `CopyPicture` of a merged region: the line spans the
 * whole region, which is why the caller passes the region's rectangle rather
 * than one cell's.
 */
function paintDiagonal(
  ctx: CanvasRenderingContext2D,
  edge: BorderEdge | null | undefined,
  up: boolean,
  down: boolean,
  x: number,
  y: number,
  w: number,
  h: number,
  fallback: string,
  zoom: number,
): void {
  if (!edge || (!up && !down) || w <= 0 || h <= 0) return;
  const color = edge.color ?? fallback;
  const ink = Math.max(1, edge.width);
  // Screen pixels like the straight edges — the zoom transform is undone here.
  const s = 1 / zoom;
  const width = ink * s;
  // The cell's own pixels: a line drawn on x+w would land on the neighbour's
  // edge, where Excel's diagonal never reaches.
  const x1 = x;
  const y1 = y;
  const x2 = x + w - s;
  const y2 = y + h - s;

  ctx.save();
  ctx.beginPath();
  ctx.rect(x, y, w, h);
  ctx.clip();
  ctx.strokeStyle = color;
  // A double diagonal has no CSS twin; two thin strokes to either side of the
  // line is the same construction `strokeEdge` uses.
  const double = edge.line === "double";
  ctx.lineWidth = double ? Math.max(1, ink / 3) * s : width;
  ctx.lineCap = "butt";
  ctx.setLineDash(double ? [] : borderDash(edge.line).map((n) => n * s));
  const off = (ink / 3) * s;
  const offsets = double ? [-off, off] : [0];
  const segment = (ax: number, ay: number, bx: number, by: number, off: number) => {
    const length = Math.hypot(bx - ax, by - ay) || 1;
    const nx = (-(by - ay) / length) * off;
    const ny = ((bx - ax) / length) * off;
    ctx.beginPath();
    ctx.moveTo(ax + nx, ay + ny);
    ctx.lineTo(bx + nx, by + ny);
    ctx.stroke();
  };
  for (const off of offsets) {
    if (down) segment(x1, y1, x2, y2, off);
    if (up) segment(x1, y2, x2, y1, off);
  }
  ctx.restore();
}

/**
 * Excel's note mark: a 6×6 pure-red triangle whose right angle sits in the
 * cell's top-right corner, one pixel down from its top. Measured off a 1:1
 * `CopyPicture` — the mark is part of what Excel copies, and it scales with the
 * zoom like the cell it belongs to.
 */
function paintNoteMark(ctx: CanvasRenderingContext2D, x: number, y: number, w: number): void {
  // One run per row rather than a path: the 45° hypotenuse then lands on whole
  // pixels, as Excel's does, instead of being spread over an antialiased edge.
  for (let row = 0; row < 6; row += 1) {
    fill(ctx, x + w - 6 + row, y + 1 + row, 6 - row, 1, NOTE_MARK);
  }
}

/**
 * A cell's four sides. Each is drawn on its boundary and extends away from the
 * cell, so the neighbour sharing it lands on the same pixels and the two agree
 * whichever of them paints second.
 */
function paintEdges(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  edges: ReturnType<typeof resolvedEdges>,
  x: number,
  y: number,
  w: number,
  h: number,
  origin: Point,
): void {
  // A file that names no colour means Excel's automatic ink, which is the
  // window text colour — black. A producer that writes `<left style="thin"/>`
  // with no `<color>` child is leaving it out, not asking for a faint rule.
  const fallback = view.theme.foreground;
  if (edges.top) strokeEdge(ctx, edges.top, "h", x, y, w, fallback, view.zoom, origin.x);
  if (edges.bottom) strokeEdge(ctx, edges.bottom, "h", x, y + h, w, fallback, view.zoom, origin.x);
  if (edges.left) strokeEdge(ctx, edges.left, "v", x, y, h, fallback, view.zoom, origin.y);
  if (edges.right) strokeEdge(ctx, edges.right, "v", x + w, y, h, fallback, view.zoom, origin.y);
}

/**
 * A selection ring, `RING_W` pixels thick, on the four pixels a cell's own
 * border would be drawn on — left and top at the cell's own coordinates, right
 * and bottom one past its last pixel, which is the neighbour's first.
 *
 * That is `paintEdges`'s convention, and it has to be the ring's too: inset so
 * that the right and bottom sides landed on the cell's last pixel, a bordered
 * cell showed the green line *and* the border beside it — those two sides read
 * as twice the thickness of the left and top, where the ring sits exactly on
 * the border and covers it.
 */
function ring(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  color: string,
  zoom: number,
): void {
  if (w <= 0 || h <= 0) return;
  // Screen pixels like the borders: one screen pixel in view space is 1/zoom.
  const s = 1 / zoom;
  const t = RING_W * s;
  fill(ctx, x, y, w + s, t, color);
  fill(ctx, x, y + h - t + s, w + s, t, color);
  fill(ctx, x, y, t, h + s, color);
  fill(ctx, x + w - t + s, y, t, h + s, color);
}

/** A 1px frame, four filled edges — the outline buttons' border, which is a
 *  hairline in Excel. `ring` is the selection's 2px rule and reads as too
 *  heavy here. */
function frame(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  color: string,
): void {
  if (w <= 0 || h <= 0) return;
  line(ctx, x, y, w, 1, color);
  line(ctx, x, y + h - 1, w, 1, color);
  line(ctx, x, y, 1, h, color);
  line(ctx, x + w - 1, y, 1, h, color);
}

/** Whether two rectangles share a cell. */
function overlapsRect(a: MergeRect, b: MergeRect): boolean {
  return (
    a.row < b.row + b.rows &&
    b.row < a.row + a.rows &&
    a.col < b.col + b.cols &&
    b.col < a.col + a.cols
  );
}

/**
 * The dashed rule around a copied range, crawling the way Excel's does.
 *
 * Dashed rather than solid because the selection's own rule is drawn in the same
 * ink and the two can be on screen at once. A marquee that stood still would
 * read as one more border, and a dasher drawn straight over a solid line reads
 * as a solid one — the range just copied is usually the selection as well, so
 * the gaps are painted out with the casing first. That is also what keeps the
 * ants legible over a filled or shaded cell. The stroke state is the only thing
 * here that has to be undone, so it is saved and restored rather than reset by
 * hand.
 */
function marquee(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  phase: number,
  casing: string,
  zoom: number,
): void {
  if (w <= 0 || h <= 0) return;
  // The same box `ring` fills, struck as one centred path instead of four
  // rectangles: a stroke spreads half its width either side of the path, so the
  // path is inset half a width from the box's outer edge and the dashes land on
  // exactly the pixels the selection's own rule covers.
  const s = 1 / zoom;
  const t = RING_W * s;
  const px = x + t / 2;
  const py = y + t / 2;
  const pw = w + s - t;
  const ph = h + s - t;
  ctx.save();
  ctx.lineWidth = t;
  ctx.strokeStyle = casing;
  ctx.strokeRect(px, py, pw, ph);
  ctx.strokeStyle = ACCENT_INK;
  ctx.setLineDash([4 * s, 3 * s]);
  ctx.lineDashOffset = -phase * s;
  ctx.strokeRect(px, py, pw, ph);
  ctx.restore();
}

/** The visible rows, as sheet rows, for a paint pass. */
function shownRows(view: GridView): ShownRow[] {
  const out: ShownRow[] = [];
  for (let display = view.rowStart; display < view.rowEnd; display += 1) {
    const sheetRow = view.sheetRowOf(display);
    if (sheetRow >= 0) out.push({ sheetRow, display });
  }
  return out;
}

// ---------------------------------------------------------------------------
// Base layer
// ---------------------------------------------------------------------------

/**
 * Whether a region covers a cell: a merged region, or the run one cell's text is
 * centred across. Which set is asked is the caller's.
 *
 * Both sets are keyed by the sheet's own width, and this pass goes on drawing
 * past that width into the blank area — where a column would be read as a cell
 * of the row below and answer for it. That is what left a selected row's colour
 * missing from the columns a merge stood above, and what leaves those same
 * columns of the row above undrawn on a sheet whose gridlines are on. Nothing
 * out there belongs to a region, so the question is answered before the key is
 * built.
 */
function inRegion(view: GridView, covered: Set<number>, sheetRow: number, col: number): boolean {
  if (col >= view.sheetCols) return false;
  return covered.has(cellKey(view.sheetCols, sheetRow, col));
}

/**
 * The merged region a cell belongs to. The cell map holds every region in the
 * window, but a selection, a focus cross or a lit gutter can point at a region
 * that has been scrolled out of it, so the view's full list is the fallback.
 */
function mergeAround(view: GridView, row: number, col: number): MergeRect | null {
  const at = view.mergeView.at.get(cellKey(view.sheetCols, row, col));
  if (at) return at;
  return (
    view.merges.find(
      (rect) =>
        row >= rect.row &&
        row < rect.row + rect.rows &&
        col >= rect.col &&
        col < rect.col + rect.cols,
    ) ?? null
  );
}

/**
 * Whether a cell paints a fill of its own. Gridlines are drawn under fills, so
 * an edge either side of which something is filled is not drawn at all — Excel's
 * own picture of a solid block has no rules inside it or along its edge, and the
 * empty cell beside a filled one loses that edge too.
 *
 * A merged cell answers for its whole region: the anchor's fill is the one
 * Excel paints, whatever the covered cells carry.
 */
function hasFill(view: GridView, row: number, col: number): boolean {
  if (row < 0 || row >= view.sheetRows || col < 0 || col >= view.sheetCols) {
    return false;
  }
  const merge = view.mergeView.at.get(cellKey(view.sheetCols, row, col));
  const at = merge ?? { row, col };
  const style = view.styleAt(at.row, at.col);
  return (style?.fill ?? null) !== null || (style?.pattern ?? null) !== null;
}

/** Whether any cell of a column/row stretch is filled, for a span's own edges. */
function columnFilled(view: GridView, col: number, from: number, to: number): boolean {
  for (let row = from; row <= to; row += 1) if (hasFill(view, row, col)) return true;
  return false;
}

function rowFilled(view: GridView, row: number, from: number, to: number): boolean {
  for (let col = from; col <= to; col += 1) if (hasFill(view, row, col)) return true;
  return false;
}

/**
 * A cell's key in one of the sparse per-cell maps, or null past the sheet's own
 * columns. The blank area is drawn as cells too, and a key built out there
 * collides with a real cell of the next row — the shape `inRegion` already
 * guards the merge and run sets against.
 */
function keyInSheet(view: GridView, row: number, col: number): number | null {
  if (col >= view.sheetCols) return null;
  return cellKey(view.sheetCols, row, col);
}

export function paintBase(ctx: CanvasRenderingContext2D, view: GridView): PaintStats {
  const stats: PaintStats = {
    rows: 0,
    cols: 0,
    spans: 0,
    texts: 0,
    surfaceMs: 0,
    surfaceFills: 0,
    textMs: 0,
    styleResolved: 0,
    styleMemoHits: 0,
  };
  const ox = originX(view);
  const oy = originY(view);
  // The transform the caller set, which is what `fill` snaps to.
  setPaintScale(ctx);

  ctx.clearRect(0, 0, view.width, view.height);

  // The page, and the grey Excel shades everything outside the print area with.
  const cellX = view.headerW;
  const cellY = view.headerH;
  const cellW = view.width - view.headerW;
  const cellH = view.height - view.headerH;

  const page = printRect(view, ox, oy);
  fill(ctx, cellX, cellY, cellW, cellH, page ? OUTSIDE_PRINT : view.theme.background);
  if (page) {
    fill(ctx, page.x0, page.y0, page.x1 - page.x0, page.y1 - page.y0, view.theme.background);
  }

  const rows = shownRows(view);
  const spans = collectSpans(view);
  stats.rows = rows.length;
  stats.cols = view.colEnd - view.colStart;
  stats.spans = spans.length;

  /**
   * A merged region's covered cells are not cells — the region is one box. A
   * Center-Across run's are: Excel does not merge them, it only centres one
   * cell's text across the run, so each keeps its own fill, gridline and
   * border. Drawing a run as one box hid the author's own box edges inside it —
   * a `medium` right border on the run's last cell is exactly where such a
   * table ends.
   */
  const merged = (sheetRow: number, col: number) =>
    inRegion(view, view.mergeView.covered, sheetRow, col);
  const inRun = (sheetRow: number, col: number) =>
    inRegion(view, view.centerRuns.covered, sheetRow, col);

  // Everything the text sits on: fills, print shading, gridlines, borders.
  const surfaceStarted = performance.now();
  const fillsBefore = fillCount();
  for (const span of spans) {
    if (span.kind === "merge") paintSpanSurface(ctx, view, ox, oy, page, span);
  }
  for (const { sheetRow, display } of rows) {
    const y = oy + view.rows.offsets[display];
    const h = spanAt(view.rows.offsets, display);
    for (let c = view.colStart; c < view.colEnd; c += 1) {
      // Excel draws nothing of a hidden column, and it has no width to draw in:
      // its corner would otherwise place a note's mark or a border pixel on the
      // edge of the visible column beside it.
      if (view.hiddenCols.has(c)) continue;
      if (merged(sheetRow, c)) continue;
      paintCellSurface(ctx, view, ox, sheetRow, c, y, h, page);
    }
  }
  stats.surfaceMs = performance.now() - surfaceStarted;
  stats.surfaceFills = fillCount() - fillsBefore;

  // Over the fills, under the text. Excel's page number shows through a cell
  // that carries a background colour — measured on a filled block where the
  // watermark is plainly on top of it — while the cell's own text still draws
  // over the watermark.
  if (page) paintPageNumbers(ctx, view, ox, oy);

  // Then every string, over all of it. Excel lets a left-aligned value run on
  // into the empty cells beside it and draws that spill across their fills and
  // gridlines. Painting the text together with the cell it belongs to put the
  // neighbour's background over the spill instead, which cut such a value off
  // at its own edge whenever the neighbouring cell carried a fill.
  //
  // A run's cells are skipped here and drawn by the run itself, because its
  // text is centred across the whole run rather than inside one of its cells.
  const textStarted = performance.now();
  for (const span of spans) paintSpanText(ctx, view, span);
  const mergeWalls = mergeWallsLeftOfWindow(view, rows);
  for (const { sheetRow, display } of rows) {
    const y = oy + view.rows.offsets[display];
    const h = spanAt(view.rows.offsets, display);
    /**
     * The value whose overflow reaches into this row's window from the left.
     * Excel keeps drawing an unwrapped value as the window scrolls along it —
     * the anchor leaves the left edge, but the part of the string still on
     * screen stays drawn, and a `CopyPicture` of the scrolled window shows it.
     */
    const spill = spillFromLeft(view, sheetRow, mergeWalls.get(sheetRow));
    if (spill !== null && paintCellText(ctx, view, ox, sheetRow, spill, y, h)) {
      stats.texts += 1;
    }
    for (let c = view.colStart; c < view.colEnd; c += 1) {
      // A hidden column's value is not drawn at all — Excel hides the column,
      // not only its width. Painting it let `valueBox` treat the collapsed
      // column as empty room and spill its text across the visible column
      // beside it, which is not where Excel shows anything.
      if (view.hiddenCols.has(c)) continue;
      if (merged(sheetRow, c) || inRun(sheetRow, c)) continue;
      if (paintCellText(ctx, view, ox, sheetRow, c, y, h)) stats.texts += 1;
    }
  }
  stats.textMs = performance.now() - textStarted;

  // Over the cells: a break falls on a cell boundary, and Excel draws its line
  // across whatever the page holds rather than only where it is empty.
  if (page) paintPageBreaks(ctx, view, ox, oy, page);
  // The box moves with its pane; in the ordinary view the DOM overlay draws
  // it instead, at the scroller's own offset.
  if (view.printArea && view.canvasPrintArea) {
    paintPrintArea(ctx, view, ox, oy);
  }

  paintGutterBands(ctx, view, ox, oy, rows);
  stats.styleResolved = view.styleCalls.resolved;
  stats.styleMemoHits = view.styleCalls.memo;
  return stats;
}

/** One merged region or Center-Across run, measured out for both passes. */
interface Span {
  /** A merge is one box; a run is a text placement over otherwise ordinary cells. */
  kind: "merge" | "run";
  rect: MergeRect;
  /** The run's own text; a merge takes its anchor cell's. */
  text: string | null;
  style: CellStyle | null;
  kindOfCell: Cell["kind"] | undefined;
  /** Where the block lands, in draw coordinates. */
  x: number;
  y: number;
  w: number;
  h: number;
}

function collectSpans(view: GridView): Span[] {
  const ox = originX(view);
  const oy = originY(view);
  const spans: Span[] = [];

  const add = (kind: "merge" | "run", rect: MergeRect, text: string | null) => {
    const display = view.displayOfRow(rect.row);
    if (display < 0) return;
    let w = 0;
    for (let c = rect.col; c < rect.col + rect.cols; c += 1) w += spanAt(view.cols.offsets, c);
    // Every column of the region is hidden, so nothing of it is on screen —
    // and a zero-width box would still put a note's mark on the boundary.
    if (w === 0) return;
    let h = 0;
    for (let r = rect.row; r < rect.row + rect.rows; r += 1) {
      const at = view.displayOfRow(r);
      if (at >= 0) h += spanAt(view.rows.offsets, at);
    }
    spans.push({
      kind,
      rect,
      text,
      style: view.styleAt(rect.row, rect.col),
      kindOfCell: view.cellAt(rect.row, rect.col)?.kind,
      x: ox + view.cols.offsets[rect.col],
      y: oy + view.rows.offsets[display],
      w,
      h,
    });
  };

  for (const rect of view.mergeView.shown) add("merge", rect, null);
  for (const run of view.centerRuns.shown) add("run", run, run.text);
  return spans;
}

/** A span's fill, gridline and the outline Excel resolves cell by cell. */
function paintSpanSurface(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
  page: PageRect | null,
  span: Span,
): void {
  const { x, y, w, h, rect, style } = span;

  // A merged region is one cell to Excel, and a selection always lands on its
  // anchor — so its mark is read from the anchor too.
  const mark = view.markAt(rect.row, rect.col);
  fillBlock(
    ctx,
    view,
    page,
    x,
    y,
    w,
    h,
    mark ?? style?.fill ?? null,
    mark ? null : (style?.pattern ?? null),
  );

  const lastRow = rect.row + rect.rows - 1;
  const lastCol = rect.col + rect.cols - 1;
  // A gridline is one screen pixel wide at any zoom, like the borders.
  const hair = 1 / view.zoom;

  // Gridlines sit under fills: a region carrying one loses its own rules, and
  // so does an edge whose neighbour is filled. They are drawn per boundary
  // cell inside the loop below, so that an edge with a border gets none — a
  // dashed rule would otherwise show a gridline through its gaps.
  const filled = (style?.fill ?? null) !== null || (style?.pattern ?? null) !== null;

  // The region's outline, resolved one boundary cell at a time, exactly as the
  // DOM renderer did — sides facing another cell of the same region are not
  // edges and are left out.
  for (let r = rect.row; r <= lastRow; r += 1) {
    const at = view.displayOfRow(r);
    if (at < 0) continue;
    const cy = oy + view.rows.offsets[at];
    const ch = spanAt(view.rows.offsets, at);
    for (let c = rect.col; c <= lastCol; c += 1) {
      if (c < view.colStart || c >= view.colEnd) continue;
      const edges = resolvedEdges(
        view.styleAt,
        { row: r, col: c, rows: 1, cols: 1 },
        { rows: view.sheetRows, cols: view.sheetCols },
        { top: r > rect.row, bottom: r < lastRow, left: c > rect.col, right: c < lastCol },
      );
      const cx = ox + view.cols.offsets[c];
      const cw = spanAt(view.cols.offsets, c);
      if (view.showGrid && !filled) {
        if (c === lastCol && !edges.right && !columnFilled(view, lastCol + 1, rect.row, lastRow)) {
          line(ctx, cx + cw - hair, cy, hair, ch, view.theme.gridline);
        }
        if (r === lastRow && !edges.bottom && !rowFilled(view, lastRow + 1, rect.col, lastCol)) {
          line(ctx, cx, cy + ch - hair, cw, hair, view.theme.gridline);
        }
      }
      paintEdges(ctx, view, edges, cx, cy, cw, ch, {
        x: view.cols.offsets[c],
        y: view.rows.offsets[at],
      });
    }
  }

  // Excel draws the diagonal across the whole region, not just the anchor
  // cell — `misc-diag.xlsx`'s merged A3:C5 is one line corner to corner.
  if (span.kind === "merge") {
    paintDiagonal(
      ctx,
      style?.border?.diagonal ?? null,
      style?.border?.diagonalUp === true,
      style?.border?.diagonalDown === true,
      x,
      y,
      w,
      h,
      view.theme.foreground,
      view.zoom,
    );
    // The region is one cell, so a note on its anchor carries its mark in the
    // region's top-right corner — not the anchor cell's, which would sit in
    // the middle of the merged label.
    const key = keyInSheet(view, rect.row, rect.col);
    if (key !== null && view.notes.has(key)) paintNoteMark(ctx, x, y, w);
  }
}

function paintSpanText(ctx: CanvasRenderingContext2D, view: GridView, span: Span): void {
  const text = span.text ?? view.cellAt(span.rect.row, span.rect.col)?.text ?? "";
  const pad = pads(view, span.style, span.kindOfCell);
  paintText(
    ctx,
    view,
    { x: span.x, y: span.y, w: span.w, h: span.h },
    text,
    span.style,
    span.kindOfCell,
    pad.left,
    pad.right,
    view.cellRich.get(cellKey(view.sheetCols, span.rect.row, span.rect.col)) ?? null,
  );
}

/** One ordinary cell's fill, gridline and borders — the pass before the text. */
function paintCellSurface(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  sheetRow: number,
  col: number,
  y: number,
  h: number,
  page: PageRect | null,
): void {
  const x = ox + view.cols.offsets[col];
  const w = spanAt(view.cols.offsets, col);
  const style = view.styleAt(sheetRow, col);
  const own = style?.fill ?? null;
  const pattern = style?.pattern ?? null;
  const mark = view.markAt(sheetRow, col);
  const key = keyInSheet(view, sheetRow, col);

  if (view.outsidePrint(sheetRow, col)) {
    // Outside the print area the page-break shade is the whole of what Excel
    // draws — a review mark included, so a row filled with the bucket stops at
    // the print area's edge instead of running on across the sheet. Already
    // OUTSIDE_PRINT: paintBase flooded the whole cell area with it and then cut
    // the page rect back out in the sheet's own background, so shading the cell
    // again would only repaint the colour that is underneath it. The one page
    // rect that cannot be measured — its first row hidden — leaves no flood to
    // lean on, and that cell does have to shade itself.
    if (!page) fill(ctx, x, y, w, h, OUTSIDE_PRINT);
  } else if (mark) {
    // A mark is the reader's own, so it takes the cell whole — over the file's
    // fill, and over its pattern.
    fill(ctx, x, y, w, h, mark);
  } else if (own) {
    fill(ctx, x, y, w, h, own);
  } else if (pattern) {
    paintPattern(ctx, view, x, y, w, h, pattern);
  }

  // Excel draws a data bar over the cell's fill and under its gridline, as a
  // gradient that runs from the rule's colour to a much lighter one across the
  // bar's own width. Its dark end stays on the axis, so a negative bar — which
  // runs right to left — reads light at its far end.
  const bar = key === null ? undefined : view.dataBars.get(key);
  if (bar) {
    const from = x + w * Math.min(bar.from, bar.to);
    const to = x + w * Math.max(bar.from, bar.to);
    if (to > from) {
      const gradient = ctx.createLinearGradient(from, y, to, y);
      const light = lighten(bar.color, 0.83);
      gradient.addColorStop(0, bar.negative ? light : bar.color);
      gradient.addColorStop(1, bar.negative ? bar.color : light);
      ctx.fillStyle = gradient;
      ctx.fillRect(from, y, to - from, h);
    }
    if (bar.axis !== null && bar.axis !== undefined) {
      // A crisp pixel, the way Excel draws the axis; a fractional x would be
      // spread over two pixels and read grey.
      ctx.fillStyle = bar.axisColor ?? "#000000";
      ctx.fillRect(Math.round(x + w * bar.axis), y, 1, h);
    }
  }

  // An icon-set mark sits at the cell's left, centred vertically. The value is
  // still drawn, moved right past the mark — see paintCellText.
  const icon = key === null ? undefined : view.icons.get(key);
  if (icon) {
    paintConditionalIcon(
      ctx,
      x + CELL_PAD_LEFT,
      y + (h - ICON_SIZE) / 2,
      ICON_SIZE,
      icon.family,
      icon.level,
    );
  }

  // The hairline grid, before the borders so a border wins where both land. It
  // lies under fills as well: an edge with a filled cell on either side is not
  // drawn, which is what turns a filled block into a solid rectangle.
  //
  // An edge that carries a border gets no gridline at all: a dashed or dotted
  // rule leaves its gaps open, and a gridline underneath showed through them,
  // so the whole edge read as a solid line.
  //
  // Excel drops the borders between the cells of a Center-Across run: the run
  // is one box, so only its outer edges are drawn. Without this every cell kept
  // its own left and right rule, and a header centred across a dozen columns
  // came out as a dozen little boxes.
  const run = key === null ? undefined : view.centerRuns.at.get(key);
  const edges = resolvedEdges(
    view.styleAt,
    { row: sheetRow, col, rows: 1, cols: 1 },
    { rows: view.sheetRows, cols: view.sheetCols },
    run ? { left: col > run.col, right: col < run.col + run.cols - 1 } : undefined,
  );
  if (view.showGrid) {
    const hair = 1 / view.zoom;
    if (!edges.right && !own && !pattern && !hasFill(view, sheetRow, col + 1)) {
      line(ctx, x + w - hair, y, hair, h, view.theme.gridline);
    }
    if (!edges.bottom && !own && !pattern && !hasFill(view, sheetRow + 1, col)) {
      line(ctx, x, y + h - hair, w, hair, view.theme.gridline);
    }
  }

  const display = view.displayOfRow(sheetRow);
  paintEdges(ctx, view, edges, x, y, w, h, {
    x: view.cols.offsets[col],
    y: display >= 0 ? view.rows.offsets[display] : 0,
  });

  paintDiagonal(
    ctx,
    style?.border?.diagonal ?? null,
    style?.border?.diagonalUp === true,
    style?.border?.diagonalDown === true,
    x,
    y,
    w,
    h,
    view.theme.foreground,
    view.zoom,
  );

  // A note's mark goes over the fill and the borders, in the corner Excel puts
  // it in. A merged region's covered cells are not painted, so a note on one
  // of them — Excel does not show a mark there either — draws nothing; a note
  // on the region's anchor is marked by `paintSpanSurface`, across the region.
  if (key !== null && view.notes.has(key)) paintNoteMark(ctx, x, y, w);
}

/**
 * The rightmost column each visible row's merges cover before the window
 * starts, with no entry for a row that has none.
 *
 * A merged cell blocks a neighbour's overflow even when it holds nothing —
 * `CopyPicture` of a long value reaching an empty `B1:C1` merge stops the
 * string at B1 — so the walk in `spillFromLeft` has to stop there. The view's
 * merge map only holds regions that reach into the window, which is why the
 * full list is read here.
 */
function mergeWallsLeftOfWindow(view: GridView, rows: ShownRow[]): Map<number, number> {
  const walls = new Map<number, number>();
  const last = view.colStart - 1;
  if (last < 0 || view.merges.length === 0 || rows.length === 0) return walls;
  const rowLo = rows[0].sheetRow;
  const rowHi = rows[rows.length - 1].sheetRow;
  for (const merge of view.merges) {
    if (merge.col > last) continue;
    const end = merge.row + merge.rows - 1;
    if (end < rowLo || merge.row > rowHi) continue;
    const edge = Math.min(merge.col + merge.cols - 1, last);
    for (const { sheetRow } of rows) {
      if (sheetRow < merge.row || sheetRow > end) continue;
      const have = walls.get(sheetRow);
      if (have === undefined || edge > have) walls.set(sheetRow, edge);
    }
  }
  return walls;
}

/**
 * The column of the nearest value left of the window — the only cell that can
 * be spilling into it, since any other one is held back by the cell between.
 * `null` when nothing there has text or a merge is in the way. A block that
 * was never read is asked for, and the next pass walks on from there.
 */
function spillFromLeft(view: GridView, sheetRow: number, wall: number | undefined): number | null {
  const floor = Math.max(wall ?? -1, (view.leftBound ?? 0) - 1);
  let col = view.colStart - 1;
  while (col > floor) {
    // Past the used range there is no value to spill, whatever block the
    // window is in — the blank area is drawn without any cells fetched.
    if (col >= view.sheetCols) {
      col = Math.min(col, view.sheetCols - 1);
      continue;
    }
    const block = view.blockAt(sheetRow, col);
    if (block === null) {
      view.needBlock(sheetRow, col);
      return null;
    }
    const blockRow = Math.floor(sheetRow / BLOCK_ROWS) * BLOCK_ROWS;
    const line = block[sheetRow - blockRow] ?? [];
    const blockStart = Math.floor(col / BLOCK_COLS) * BLOCK_COLS;
    const lowest = Math.max(blockStart, floor + 1);
    for (; col >= lowest; col -= 1) {
      if ((line[col - blockStart]?.text ?? "") === "") continue;
      // The nearest value still holds back anything further left, but a value
      // in a hidden column is not drawn — hiding the column hides its text
      // too, so nothing of it reaches into the window.
      return view.hiddenCols.has(col) ? null : col;
    }
  }
  return null;
}

function paintCellText(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  sheetRow: number,
  col: number,
  y: number,
  h: number,
): boolean {
  const cell = view.cellAt(sheetRow, col);
  const text = cell?.text ?? "";
  if (text === "") return false;

  const x = ox + view.cols.offsets[col];
  const w = spanAt(view.cols.offsets, col);
  const style = view.styleAt(sheetRow, col);
  const key = keyInSheet(view, sheetRow, col);

  const isFilterHeader =
    view.autoFilter !== null &&
    sheetRow === view.autoFilter.row &&
    col >= view.autoFilter.col &&
    col < view.autoFilter.col + view.autoFilter.cols;

  let padLeft = CELL_PAD_LEFT;
  let padRight: number;
  if (isFilterHeader) padRight = FILTER_HEADER_PAD_RIGHT;
  else {
    const pad = pads(view, style, cell?.kind);
    padLeft = pad.left;
    padRight = pad.right;
  }
  // An icon-set mark takes the cell's left edge, so the value starts past it.
  if (key !== null && view.icons.has(key)) {
    padLeft += ICON_INSET;
  }

  // The room the value draws in, which for an unwrapped cell is not just its
  // own: see `valueBox` for where the spill stops and which cells it crosses.
  const spill = valueBox(view, sheetRow, col, w, padLeft, padRight);
  const box = {
    x: x - spill.left,
    y,
    w: spill.w,
    h,
  };

  paintText(
    ctx,
    view,
    box,
    text,
    style,
    cell?.kind,
    padLeft,
    padRight,
    key === null ? null : (view.cellRich.get(key) ?? null),
    isFilterHeader,
    spill.shift,
  );
  return true;
}

/**
 * The box an unwrapped value draws in: its own cell, plus the empty cells it
 * is allowed to run on into. Excel gives the value the room on the side its
 * alignment leans — a left-aligned label runs right, a right-aligned one runs
 * left, and a centred one runs both ways — and cuts it at the first cell that
 * holds something.
 *
 * `left` is how far the box starts before the cell's own left edge; a
 * right-aligned value's right edge, and so the end of its text, stays where
 * the cell puts it. A centred value stays centred on its own cell even when
 * one side is blocked, so its box can grow unequally: `shift` is how far the
 * centre it draws around sits from the widened box's own, which keeps the text
 * where Excel puts it while the blocked side is merely clipped.
 *
 * The field a double-click opens over a cell is this same box, which is why it
 * is here rather than inline: a column two pixels wide holds nothing readable,
 * and its value is read only because the field takes the room the value is
 * drawn in. A field the width of the column alone showed nothing at all. The
 * insets are the caller's, since a filter header's are not a cell's.
 *
 * Only two things stop the spill: a merged region's cells, which are not
 * cells at all, and a neighbour that actually holds a value. A run of
 * Center-Across cells does NOT stop it — those are ordinary empty cells that
 * merely share an alignment, and Excel keeps spilling through them. The
 * sheet's own last column is not a barrier either: Excel spills past the
 * cells the file mentions into ones it has never heard of, which is how a
 * label in the last column of a narrow sheet is read at all. What stops it
 * in the end is the value running out, or the scroller's own edge.
 */
export function valueBox(
  view: GridView,
  sheetRow: number,
  col: number,
  w: number,
  padLeft: number,
  padRight: number,
): { left: number; w: number; shift: number } {
  const cell = view.cellAt(sheetRow, col);
  const text = cell?.text ?? "";
  const style = view.styleAt(sheetRow, col);
  // A cell that shrinks to fit never reaches past its own edge.
  if (text === "" || style?.wrap || style?.shrink) return { left: 0, w, shift: 0 };
  const horizontal = horizontalOf(style, cell?.kind);
  if (horizontal !== "left" && horizontal !== "center" && horizontal !== "right") {
    return { left: 0, w, shift: 0 };
  }
  // A number or a date that does not fit is drawn as `###` by Excel — never
  // spilled, whatever side it is aligned to. Spilling one would put its digits
  // out where Excel shows the hash marks.
  if (cell?.kind === "number" || cell?.kind === "date") {
    return { left: 0, w, shift: 0 };
  }
  // Only the reach of what is drawn: a break in an unwrapped value is not a
  // space, so it does not widen the room the value spills into.
  const needed = textWidth(cellFont(view, style), flatText(text)) + padLeft + padRight;
  if (needed <= w) return { left: 0, w, shift: 0 };

  /**
   * A centred value runs both ways at once. Excel keeps it centred on the
   * cell's own middle — a neighbour holding something clips it there but does
   * not push it across — so each side is measured on its own and the two are
   * not made to match. `over` is how far the ink reaches past the cell on
   * either side; `shift` then puts the drawing centre back on the cell.
   */
  if (horizontal === "center") {
    const over = (needed - w) / 2;
    let roomLeft = 0;
    for (let next = col - 1; roomLeft < over && next >= 0; next -= 1) {
      if (inRegion(view, view.mergeView.covered, sheetRow, next)) break;
      if ((view.cellAt(sheetRow, next)?.text ?? "") !== "") break;
      roomLeft += spanAt(view.cols.offsets, next);
    }
    let roomRight = 0;
    for (let next = col + 1; roomRight < over && next < view.colEnd; next += 1) {
      if (inRegion(view, view.mergeView.covered, sheetRow, next)) break;
      if ((view.cellAt(sheetRow, next)?.text ?? "") !== "") break;
      roomRight += spanAt(view.cols.offsets, next);
    }
    const left = Math.min(roomLeft, over);
    const right = Math.min(roomRight, over);
    return { left, w: w + left + right, shift: (left - right) / 2 };
  }

  // Only as far as the value reaches: Excel runs the *drawing* box on to the
  // end of the room, and for a field this same number would be a white bar
  // across a row that is otherwise empty.
  let reached = w;
  if (horizontal === "left") {
    for (let next = col + 1; reached < needed && next < view.colEnd; next += 1) {
      if (inRegion(view, view.mergeView.covered, sheetRow, next)) break;
      if ((view.cellAt(sheetRow, next)?.text ?? "") !== "") break;
      reached += spanAt(view.cols.offsets, next);
    }
    return { left: 0, w: Math.min(reached, needed), shift: 0 };
  }
  for (let next = col - 1; reached < needed && next >= 0; next -= 1) {
    if (inRegion(view, view.mergeView.covered, sheetRow, next)) break;
    if ((view.cellAt(sheetRow, next)?.text ?? "") !== "") break;
    reached += spanAt(view.cols.offsets, next);
  }
  const width = Math.min(reached, needed);
  return { left: width - w, w: width, shift: 0 };
}

/** The opaque strips behind the row numbers and column letters. */
function paintGutterBands(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
  rows: ShownRow[],
): void {
  // With headings off there are no bands to paint, and the outline gutter
  // goes with them — it sits in the same strip, beside the numbers.
  if (!view.showHeadings) return;
  const muted = view.theme.muted;
  const grid = view.theme.gridline;
  const rowGutter = view.headerW - view.rowHeaderW;
  const colGutter = view.headerH - COL_HEADER_H;
  const numW = view.rowHeaderW;
  const numH = COL_HEADER_H;

  // The outline gutter sits between the sheet's edge and the numbers, and
  // Excel leaves it the sheet's own white rather than the header's grey.
  if (rowGutter > 0) {
    fill(ctx, 0, 0, rowGutter, view.height, view.theme.background);
  }
  if (colGutter > 0) {
    fill(ctx, 0, 0, view.width, colGutter, view.theme.background);
  }
  fill(ctx, rowGutter, view.headerH, numW, view.height - view.headerH, muted);
  fill(ctx, view.headerW, colGutter, view.width - view.headerW, numH, muted);
  fill(ctx, rowGutter, colGutter, numW, numH, muted);

  for (const { display } of rows) {
    const y = oy + view.rows.offsets[display];
    const h = spanAt(view.rows.offsets, display);
    // A row scrolled up behind the header band would otherwise lay its rule
    // across the corner and the grouping gutter — a line of the sheet showing
    // through chrome that is meant to cover it.
    if (y + h - 1 < view.headerH) continue;
    line(ctx, rowGutter, y + h - 1, numW, 1, grid);
  }
  for (let c = view.colStart; c < view.colEnd; c += 1) {
    const x = ox + view.cols.offsets[c];
    const w = spanAt(view.cols.offsets, c);
    // Same for a column scrolled under the row header.
    if (x + w - 1 < view.headerW) continue;
    line(ctx, x + w - 1, colGutter, 1, numH, grid);
  }
  // The two sides separating the gutters from the cells, and the corner's own.
  line(ctx, view.headerW - 1, 0, 1, view.height, grid);
  line(ctx, 0, view.headerH - 1, view.width, 1, grid);

  paintOutlineGutter(ctx, view, ox, oy);
}

/**
 * Excel's grouping brackets, their end caps, the dotted continuation of a
 * deeper level, and the +/- buttons on each group's summary line.
 *
 * The gutter is one 24px strip per level; a group's bracket runs down its
 * level's strip over the detail lines, ending in a button on the summary line.
 * A line that belongs to a group also gets a dot in the strip one level deeper,
 * which is Excel's mark that the group reaches that far without anything nested
 * there.
 */
function paintOutlineGutter(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
): void {
  const rows = view.outlineRows;
  if (rows && rows.strips > 0) {
    // Row chrome belongs to the row header, below the column band: without
    // this a row scrolled just above the viewport still has its +/- drawn at a
    // y above the cells, which lands in the corner.
    ctx.save();
    ctx.beginPath();
    ctx.rect(0, view.headerH, view.headerW, view.height - view.headerH);
    ctx.clip();
    // A summary line carries its group's button; it does not also get a dot
    // in the strip above, which is where its own level would put one.
    const buttons = new Set<number>();
    for (const group of rows.groups) {
      if (!view.hiddenRows.has(group.summary) && view.displayOfRow(group.summary) >= 0) {
        buttons.add(group.summary);
      }
    }
    for (const group of rows.groups) paintRowGroup(ctx, view, oy, group, rows.summaryAfter);
    for (const { sheetRow, display } of shownRows(view)) {
      const level = rows.levels.get(sheetRow);
      if (!level || level >= rows.strips) continue;
      // A hidden row takes no room, so its "centre" is a boundary another row
      // already owns; Excel marks only the rows it shows.
      if (view.hiddenRows.has(sheetRow) || buttons.has(sheetRow)) continue;
      const y = oy + view.rows.offsets[display] + spanAt(view.rows.offsets, display) / 2;
      fill(ctx, stripLine(level), Math.round(y) - 1, 2, 2, OUTLINE_LINE_COLOR);
    }
    ctx.restore();
  }
  const cols = view.outlineCols;
  if (cols && cols.strips > 0) {
    // The same for columns, whose chrome lives right of the row header.
    ctx.save();
    ctx.beginPath();
    ctx.rect(view.headerW, 0, view.width - view.headerW, view.headerH);
    ctx.clip();
    const buttons = new Set<number>();
    for (const group of cols.groups) {
      if (!view.hiddenCols.has(group.summary)) buttons.add(group.summary);
    }
    for (const group of cols.groups) paintColGroup(ctx, view, ox, group, cols.summaryAfter);
    for (let col = view.colStart; col < view.colEnd; col += 1) {
      if (view.hiddenCols.has(col)) continue;
      const level = cols.levels.get(col);
      if (!level || level >= cols.strips || buttons.has(col)) continue;
      const x = ox + view.cols.offsets[col] + spanAt(view.cols.offsets, col) / 2;
      fill(ctx, Math.round(x) - 1, stripLine(level), 2, 2, OUTLINE_LINE_COLOR);
    }
    ctx.restore();
  }
  if (rows && rows.strips > 0) {
    for (let index = 0; index < rows.strips; index += 1) {
      paintLevelButton(ctx, view, index, false);
    }
  }
  if (cols && cols.strips > 0) {
    for (let index = 0; index < cols.strips; index += 1) {
      paintLevelButton(ctx, view, index, true);
    }
  }
}

/** One row group's bracket and its +/- button. */
function paintRowGroup(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  oy: number,
  group: OutlineGroup,
  summaryAfter: boolean,
): void {
  const summary = view.displayOfRow(group.summary);
  if (summary < 0 || view.hiddenRows.has(group.summary)) return;
  // A pane draws the rows its own window holds; without this a frozen pane
  // would place the button of a scrolling row inside its own clip.
  if (summary < view.rowStart || summary >= view.rowEnd) return;
  const open = groupOpen(group, view.hiddenRows, view.displayOfRow);
  const x = stripLine(group.level - 1);
  if (open) {
    let first = -1;
    let last = -1;
    for (let row = group.from; row <= group.to; row += 1) {
      if (view.hiddenRows.has(row)) continue;
      const display = view.displayOfRow(row);
      if (display < 0) continue;
      if (first < 0) first = display;
      last = display;
    }
    if (first >= 0) {
      const top = oy + view.rows.offsets[first];
      const bottom = oy + view.rows.offsets[last] + spanAt(view.rows.offsets, last);
      fill(ctx, x, top, OUTLINE_LINE_W, bottom - top, OUTLINE_LINE_COLOR);
      // The cap sits at the end away from the summary, toward the numbers.
      const capY = summaryAfter ? top : bottom - OUTLINE_LINE_W;
      fill(ctx, x, capY, OUTLINE_CAP, OUTLINE_LINE_W, OUTLINE_LINE_COLOR);
    }
  }
  const y = oy + view.rows.offsets[summary];
  const box = groupButtonBox(group.level - 1, y, spanAt(view.rows.offsets, summary), false);
  paintOutlineButton(ctx, box.x, box.y, box.w, open);
}

/** One column group's bracket and its +/- button. */
function paintColGroup(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  group: OutlineGroup,
  summaryAfter: boolean,
): void {
  const summary = group.summary;
  if (summary < 0 || view.hiddenCols.has(summary)) return;
  if (summary < view.colStart || summary >= view.colEnd) return;
  let first = -1;
  let last = -1;
  for (let col = group.from; col <= group.to; col += 1) {
    if (view.hiddenCols.has(col)) continue;
    if (first < 0) first = col;
    last = col;
  }
  const open = first >= 0;
  const y = stripLine(group.level - 1);
  if (open) {
    const left = ox + view.cols.offsets[first];
    const right = ox + view.cols.offsets[last] + spanAt(view.cols.offsets, last);
    fill(ctx, left, y, right - left, OUTLINE_LINE_W, OUTLINE_LINE_COLOR);
    // Same rule as rows, rotated: the cap is away from the summary, toward
    // the letters, so a summary on the right puts it at the left end.
    const capX = summaryAfter ? left : right - OUTLINE_LINE_W;
    fill(ctx, capX, y, OUTLINE_LINE_W, OUTLINE_CAP, OUTLINE_LINE_COLOR);
  }
  const x = ox + view.cols.offsets[summary];
  const box = groupButtonBox(group.level - 1, x, spanAt(view.cols.offsets, summary), true);
  paintOutlineButton(ctx, box.x, box.y, box.w, open);
}

/** The 24px +/- square on a summary line. */
function paintOutlineButton(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  size: number,
  open: boolean,
): void {
  if (size < 6) return;
  const s = Math.round(size);
  const bx = Math.round(x);
  const by = Math.round(y);
  fill(ctx, bx, by, s, s, OUTLINE_BUTTON_FACE);
  frame(ctx, bx, by, s, s, OUTLINE_BUTTON_BORDER);
  const cx = bx + s / 2;
  const cy = by + s / 2;
  // Two 2px bars rather than a font glyph. Excel's mark is 8px long in its
  // 24px box — a third of it — so the bar keeps that share at any button size.
  const arm = Math.max(2, Math.round(s / 6));
  fill(ctx, Math.round(cx - arm), Math.round(cy) - 1, arm * 2, 2, OUTLINE_BUTTON_INK);
  if (!open) fill(ctx, Math.round(cx) - 1, Math.round(cy - arm), 2, arm * 2, OUTLINE_BUTTON_INK);
}

/** The corner's level buttons: rows horizontal, columns vertical. */
function paintLevelButton(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  index: number,
  vertical: boolean,
): void {
  const rect = vertical
    ? colLevelButtonRect(index, view.headerW - view.rowHeaderW, view.rowHeaderW)
    : rowLevelButtonRect(index, view.headerH - COL_HEADER_H);
  // Excel numbers them from 1: the level to show, so a sheet with one group
  // has a 1 (all closed) and a 2 (all open).
  if (rect.w < 6 || rect.h < 6) return;
  fill(ctx, rect.x, rect.y, rect.w, rect.h, OUTLINE_BUTTON_FACE);
  frame(ctx, rect.x, rect.y, rect.w, rect.h, OUTLINE_BUTTON_BORDER);
  const stack = cellFontStack(null, view.workbookFontFamily);
  const digits = Math.min(GUTTER_FONT_PX, Math.max(8, Math.round(rect.h * 0.55)));
  ctx.font = fontString(stack, digits, false);
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillStyle = OUTLINE_BUTTON_INK;
  ctx.fillText(String(index + 1), rect.x + rect.w / 2, rect.y + rect.h / 2);
  ctx.textAlign = "left";
  ctx.textBaseline = "alphabetic";
}

/**
 * The row and the column of the cursor, washed across the whole row and column.
 *
 * Under everything `paintOverlay` draws — the wash belongs to the sheet, not to
 * the selection — but inside the clip that keeps it off the header bands, so
 * the numbers and letters stay clear of it. A cursor that has been scrolled
 * out of view draws nothing: the band it belongs to is off the canvas anyway,
 * and letting the rectangle run to the viewport edge would put a stripe along
 * the top or the left that points at nothing.
 *
 * A cursor inside a run of whole rows or columns draws no cross at all. That
 * selection is already a band across the sheet, and the cell an anchor would
 * pick — the run's first column, the run's first row — is not where the reader
 * is looking; a stripe along it would point at an edge of the selection rather
 * than at a cursor.
 *
 * Where the cross goes is `focusAt` when a jump has landed, and the cursor
 * otherwise — and the cursor only when the switch is on. That is what makes a
 * search hit's cell findable on a sheet read with the switch off: the jump is
 * the one moment the reader did not choose where to look.
 */
function paintFocusCross(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
): void {
  const at = view.focusAt ?? (view.focusCell ? cursorOf(view) : null);
  if (!at) return;

  /**
   * A merged cell is one cell that spans several rows and columns, so the cross
   * has to cover the whole span. Washing only the anchor's row and column would
   * cut the region into a top band and a left band and read as several cells
   * again — which is the one thing a merged cell is not.
   */
  const merge = mergeAround(view, at.row, at.col);
  const lastRow = merge ? merge.row + merge.rows - 1 : at.row;
  const lastCol = merge ? merge.col + merge.cols - 1 : at.col;

  for (let row = merge ? merge.row : at.row; row <= lastRow; row += 1) {
    const display = view.displayOfRow(row);
    // A hidden row has no cells on screen, so there is nothing to wash.
    if (display < 0 || view.hiddenRows.has(row)) continue;
    const y = oy + view.rows.offsets[display];
    fill(ctx, 0, y, view.width, spanAt(view.rows.offsets, display), FOCUS_WASH);
  }

  for (
    let col = Math.max(merge ? merge.col : at.col, view.colStart);
    col <= Math.min(lastCol, view.colEnd - 1);
    col += 1
  ) {
    if (view.hiddenCols.has(col)) continue;
    const x = ox + view.cols.offsets[col];
    fill(ctx, x, 0, spanAt(view.cols.offsets, col), view.height, FOCUS_WASH);
  }
}

/** The cell the cross follows when the reader's switch is what asks for it. */
function cursorOf(view: GridView): CellPos | null {
  const area = activeArea(view.selection);
  // See the note above on why a run of whole rows or columns draws nothing.
  if (area.kind === "row" || area.kind === "column") return null;
  return selectionAnchor(view.selection);
}

// ---------------------------------------------------------------------------
// Overlay layer
// ---------------------------------------------------------------------------

export function paintOverlay(ctx: CanvasRenderingContext2D, view: GridView): void {
  ctx.clearRect(0, 0, view.width, view.height);
  const ox = originX(view);
  const oy = originY(view);
  setPaintScale(ctx);
  const rows = shownRows(view);

  // The overlay sits above the header bands, so a selected row or column that
  // has been scrolled partly under them would wash straight over the corner and
  // the grouping gutter. Excel keeps the chrome on top; so does this — the
  // labels below get their own clips.
  ctx.save();
  ctx.beginPath();
  ctx.rect(view.headerW, view.headerH, view.width - view.headerW, view.height - view.headerH);
  ctx.clip();

  paintFocusCross(ctx, view, ox, oy);

  // Excel marks one cell with an outline and anything larger with a fill — and
  // inside a fill it leaves the active cell clear and outlines that one, which
  // is what makes the corner the arrow keys will leave from visible at all. That
  // cell is the area's anchor, so it stays where the block was pinned while the
  // block is grown away from it; a Ctrl+clicked selection has one such cell too,
  // in whichever of its areas is the active one. A run of whole rows or columns
  // leaves no cell clear at all.
  const onlyCell = view.selection.kind === "cell";
  const shown = activeArea(view.selection);
  const active =
    shown.kind === "range"
      ? shown.anchor
      : shown.kind === "cell"
        ? { row: shown.row, col: shown.col }
        : null;
  for (const { sheetRow, display } of rows) {
    const y = oy + view.rows.offsets[display];
    const h = spanAt(view.rows.offsets, display);
    for (let c = view.colStart; c < view.colEnd; c += 1) {
      if (!selectionCovers(view.selection, sheetRow, c)) continue;
      // A merged region's cells are not cells and are handled below — except
      // under a band of whole rows or columns, which Excel draws straight over
      // what it crosses. A Center-Across run's cells are cells either way, so a
      // selected row lights every one of them.
      const band = selectionBandCovers(view.selection, sheetRow, c);
      if (!band && inRegion(view, view.mergeView.covered, sheetRow, c)) continue;
      const x = ox + view.cols.offsets[c];
      const w = spanAt(view.cols.offsets, c);
      if (active && active.row === sheetRow && active.col === c) {
        ring(ctx, x, y, w, h, ACCENT_INK, view.zoom);
      } else {
        fill(ctx, x, y, w, h, SELECTION_WASH);
      }
    }
  }

  // A merged region is one cell, and a selection of cells keeps it at its
  // anchor: it lights whole when that top-left is held, and not when the
  // selection merely crosses the region. A band of whole rows or columns is not
  // that — it was drawn over its own part of the region above, and the rest of
  // the region is none of its business. A Center-Across run is not merged and
  // was washed cell by cell above as well.
  for (const rect of view.mergeView.shown) {
    if (selectionBandCrosses(view.selection, rect)) continue;
    if (!selectionCovers(view.selection, rect.row, rect.col)) continue;
    const display = view.displayOfRow(rect.row);
    if (display < 0) continue;
    const x = ox + view.cols.offsets[rect.col];
    const y = oy + view.rows.offsets[display];
    let w = 0;
    for (let c = rect.col; c < rect.col + rect.cols; c += 1) w += spanAt(view.cols.offsets, c);
    let h = 0;
    for (let r = rect.row; r < rect.row + rect.rows; r += 1) {
      const at = view.displayOfRow(r);
      if (at >= 0) h += spanAt(view.rows.offsets, at);
    }
    if (onlyCell) ring(ctx, x, y, w, h, ACCENT_INK, view.zoom);
    else fill(ctx, x, y, w, h, SELECTION_WASH);
  }

  // Excel draws one rule around the whole block rather than a box per cell —
  // and one around each block of a Ctrl+clicked selection, which is what says
  // where one area of it ends and the next begins.
  for (const area of areasOf(view.selection)) {
    if (area.kind !== "range") continue;
    const top = view.displayOfRow(area.row);
    const bottom = view.displayOfRow(area.row + area.rows - 1);
    const right = Math.min(view.sheetCols - 1, area.col + area.cols - 1);
    if (top >= 0 && bottom >= 0) {
      const x = ox + view.cols.offsets[area.col];
      const y = oy + view.rows.offsets[top];
      ring(
        ctx,
        x,
        y,
        view.cols.offsets[right + 1] - view.cols.offsets[area.col],
        view.rows.offsets[bottom + 1] - view.rows.offsets[top],
        ACCENT_INK,
        view.zoom,
      );
    }
  }

  // Excel's in-cell dropdown, on the active cell alone: a small button at the
  // right edge, which a list validation offers its choices through. It is not
  // drawn for a file that turned the dropdown off, and the attribute that says
  // so is inverted in the format.
  if (active) {
    const rule = view.validationAt(active.row, active.col);
    if (rule?.kind === "list" && !rule.hideDropdown) {
      const display = view.displayOfRow(active.row);
      if (display >= 0) {
        const x = ox + view.cols.offsets[active.col];
        const y = oy + view.rows.offsets[display];
        const w = spanAt(view.cols.offsets, active.col);
        const h = spanAt(view.rows.offsets, display);
        if (w > 0 && h > 0) {
          const size = Math.min(16, Math.max(9, h - 2));
          // Excel draws the button *outside* the cell: it starts on the right
          // border and hangs over the next column, pinned to the bottom edge
          // (measured 16x16, its bottom 2 px above the cell's).
          const bx = x + w - 1;
          const by = y + h - size - 2;
          fill(ctx, bx, by, size, size, view.theme.background);
          ring(ctx, bx, by, size, size, view.theme.border, view.zoom);
          const cx = bx + size / 2;
          const cy = by + size / 2;
          ctx.fillStyle = view.theme.mutedForeground;
          ctx.beginPath();
          ctx.moveTo(cx - 3.5, cy - 1.5);
          ctx.lineTo(cx + 3.5, cy - 1.5);
          ctx.lineTo(cx, cy + 2.5);
          ctx.closePath();
          ctx.fill();
        }
      }
    }
  }

  // What Ctrl+C took, if it was taken here. Drawn over the selection's own
  // rule, so a copied block that is also selected keeps both.
  for (const taken of view.copied) {
    // A merged cell is one cell to the grid and a block to Excel, whose marquee
    // is drawn around the whole of it — so the copied rectangle is grown over any
    // merged region it reaches into before it is outlined. Merged regions never
    // overlap one another, so one pass is enough. The range ring above needs none
    // of this: it is drawn from the region itself.
    let rect = taken;
    for (const merge of view.merges) {
      if (!overlapsRect(rect, merge)) continue;
      const row = Math.min(rect.row, merge.row);
      const col = Math.min(rect.col, merge.col);
      rect = {
        row,
        col,
        rows: Math.max(rect.row + rect.rows, merge.row + merge.rows) - row,
        cols: Math.max(rect.col + rect.cols, merge.col + merge.cols) - col,
      };
    }
    const top = view.displayOfRow(rect.row);
    const bottom = view.displayOfRow(rect.row + rect.rows - 1);
    if (top >= 0 && bottom >= 0) {
      const right = Math.min(view.sheetCols - 1, rect.col + rect.cols - 1);
      marquee(
        ctx,
        ox + view.cols.offsets[rect.col],
        oy + view.rows.offsets[top],
        view.cols.offsets[right + 1] - view.cols.offsets[rect.col],
        view.rows.offsets[bottom + 1] - view.rows.offsets[top],
        view.ants,
        view.theme.background,
        view.zoom,
      );
    }
  }

  ctx.restore();
  paintGutterLabels(ctx, view, ox, oy, rows);
}

/**
 * The row numbers and column letters, and the tint on the ones a selection
 * reaches. They live on the overlay rather than with the gutter bands so the
 * tint can lie under the label and not over it — a translucent green across
 * dark text would read as a smudge.
 */
function paintGutterLabels(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
  rows: ShownRow[],
): void {
  if (!view.showHeadings) return;
  const stack = cellFontStack(null, view.workbookFontFamily);
  ctx.font = fontString(stack, GUTTER_FONT_PX, false);
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  const rowGutter = view.headerW - view.rowHeaderW;
  const colGutter = view.headerH - COL_HEADER_H;

  // Each strip is clipped to itself, because both passes walk cells that begin
  // off screen: the first visible row is above the viewport once it is scrolled
  // at all, and its number is drawn at that row's centre — which is inside the
  // corner where the two headers meet. A column walked from the left does the
  // same to the same corner. The clip is what keeps each label on its own strip.
  ctx.save();
  ctx.beginPath();
  ctx.rect(rowGutter, view.headerH, view.rowHeaderW, view.height - view.headerH);
  ctx.clip();

  for (const { sheetRow, display } of rows) {
    // A hidden row carries no number in Excel, and has no room for one here.
    if (view.hiddenRows.has(sheetRow)) continue;
    const y = oy + view.rows.offsets[display];
    const h = spanAt(view.rows.offsets, display);
    const lit = litRow(view.selection, sheetRow, view);
    if (lit) {
      fill(ctx, rowGutter, y, view.rowHeaderW - 1, h, GUTTER_TINT);
      ctx.font = fontString(stack, GUTTER_FONT_PX, true);
    } else {
      ctx.font = fontString(stack, GUTTER_FONT_PX, false);
    }
    // A filter's own range keeps Excel's blue on the numbers of the rows it
    // shows — not on the row that carries the filter buttons, and not past its
    // last row. It is the sheet's only mark that rows are missing from it.
    const filtering =
      view.filtering &&
      view.autoFilter !== null &&
      sheetRow > view.autoFilter.row &&
      sheetRow < view.autoFilter.row + view.autoFilter.rows;
    ctx.fillStyle = lit ? ACCENT_INK : filtering ? FILTERED_INK : view.theme.mutedForeground;
    ctx.fillText(String(sheetRow + 1), rowGutter + view.rowHeaderW / 2, y + h / 2);
  }
  ctx.restore();

  ctx.save();
  ctx.beginPath();
  ctx.rect(view.headerW, colGutter, view.width - view.headerW, COL_HEADER_H);
  ctx.clip();

  for (let c = view.colStart; c < view.colEnd; c += 1) {
    // The letter goes with the column, as it does in Excel's own header.
    if (view.hiddenCols.has(c)) continue;
    const x = ox + view.cols.offsets[c];
    const w = spanAt(view.cols.offsets, c);
    const lit = litColumn(view.selection, c, view);
    if (lit) {
      fill(ctx, x, colGutter, w, COL_HEADER_H - 1, GUTTER_TINT);
      ctx.font = fontString(stack, GUTTER_FONT_PX, true);
    } else {
      ctx.font = fontString(stack, GUTTER_FONT_PX, false);
    }
    ctx.fillStyle = lit ? ACCENT_INK : view.theme.mutedForeground;
    ctx.fillText(columnLabel(c), x + w / 2, colGutter + COL_HEADER_H / 2);
  }
  ctx.restore();
}

function litRow(selection: Selection, row: number, view: GridView): boolean {
  return areasOf(selection).some((area) => {
    switch (area.kind) {
      case "row":
      case "range":
        return row >= area.row && row < area.row + area.rows;
      case "cell": {
        // A merged cell stands for every row it spans, and Excel lights all of
        // their numbers, not only the anchor's.
        const merge = mergeAround(view, area.row, area.col);
        return merge ? row >= merge.row && row < merge.row + merge.rows : area.row === row;
      }
      // A run of whole columns is every row's, which says nothing about any
      // one of them.
      case "column":
        return false;
    }
  });
}

function litColumn(selection: Selection, col: number, view: GridView): boolean {
  return areasOf(selection).some((area) => {
    switch (area.kind) {
      case "column":
      case "range":
        return col >= area.col && col < area.col + area.cols;
      case "cell": {
        const merge = mergeAround(view, area.row, area.col);
        return merge ? col >= merge.col && col < merge.col + merge.cols : area.col === col;
      }
      case "row":
        return false;
    }
  });
}
