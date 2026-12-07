import type { CellPattern } from "@/lib/data/excel";
import type { GridView } from "@/lib/render/gridView";
import { fontString } from "@/lib/render/canvasText";
import { PRINT_AREA_INSIDE, PRINT_AREA_LINE, PRINT_AREA_INK } from "@/lib/core/gridMetrics";
import { fill } from "@/lib/render/paintPrimitives";
import { paintPattern } from "@/lib/render/canvasPatterns";

/** The page's rectangle in draw coordinates. */
export interface PageRect {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

/** The page's rectangle in draw coordinates, or null when there is no print area. */
export function printRect(view: GridView, ox: number, oy: number): PageRect | null {
  const area = view.printArea;
  if (!area) return null;

  /**
   * The page's top and bottom edges, counted in the rows that are on screen.
   *
   * Not `displayOfRow(area.row + area.rows - 1)`: a page's last row is very often
   * one a filter has hidden — the total under a filtered table is the usual case
   * — and a row that is not on screen has no display index, so that lookup
   * answers -1 and `y1` came out equal to `y0`. A cut-out with no height is a
   * silent no-op, and the grey flood it exists to carve out of stayed put: a
   * sheet filtered anywhere near its last row came up grey corner to corner. The
   * rows on screen are in sheet order, so where a page's edges fall in that order
   * is a bisection.
   */
  const displays = view.rows.offsets.length - 1;
  const upTo = (sheetRow: number): number => {
    let lo = 0;
    let hi = displays;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (view.sheetRowOf(mid) <= sheetRow) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };
  const first = upTo(area.row - 1);
  const last = upTo(area.row + area.rows - 1);
  // Every row of the page hidden leaves no edge to draw a boundary at, and
  // saying so leaves the sheet unshaded rather than all grey.
  if (last <= first) return null;

  /**
   * Clamped, because a page is allowed to run past the last row and column the
   * sheet formats — that is how a document gives a page room to breathe, and
   * `$A$1:$BC$53` on a 52-row sheet is exactly that. Reading `offsets[53]` off
   * the end of the array gave `undefined` and a NaN height, which is the same
   * silent no-op by another route.
   */
  const rowAt = (display: number) =>
    view.rows.offsets[Math.min(view.rows.offsets.length - 1, Math.max(0, display))];
  const colAt = (index: number) =>
    view.cols.offsets[Math.min(view.cols.offsets.length - 1, Math.max(0, index))];
  return {
    x0: ox + colAt(area.col),
    x1: ox + colAt(area.col + area.cols),
    y0: oy + rowAt(first),
    y1: oy + rowAt(last),
  };
}

/** The ink Excel draws every page edge in. */
const PAGE_BREAK_INK = "#0000D0";
/** Automatic breaks are 2px, 9 on and 3 off; a manual break is 3px solid. */
const PAGE_BREAK_DASH = [9, 3];
/**
 * The page number watermark Page Break Preview puts in the middle of a page.
 *
 * Measured off Excel's own window: `#969696`, 340px wide and 104px tall at
 * 100% (the 170×52 recorded earlier was at 50%), the same on an 8pt sheet as
 * on a 20pt one — it is chrome, not part of the document, so the sheet's font
 * does not size it. 104 is the most it is ever drawn at; a page that cannot
 * hold it keeps it inside its own edges.
 */
const PAGE_NUMBER_INK = "#969696";
const PAGE_NUMBER_PX = 104;
/** How much of a page's width and height the number may take, a gutter each side. */
const PAGE_NUMBER_FIT_ROOM = 0.9;

/**
 * The big faint page number in the middle of every page.
 *
 * It is a watermark, not a label: it sits behind the cells, so a filled cell
 * hides it and an empty one shows it through — which is how Excel draws it.
 */
export function paintPageNumbers(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
): void {
  const breaks = view.pageBreaks;
  if (!breaks || breaks.pages.length === 0) return;
  const left = view.headerW;
  const top = view.headerH;
  const width = view.width - view.headerW;
  const height = view.height - view.headerH;

  ctx.save();
  ctx.beginPath();
  ctx.rect(left, top, width, height);
  ctx.clip();
  ctx.fillStyle = PAGE_NUMBER_INK;
  const stack = view.uiFont;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  let sized = 0;
  for (const page of breaks.pages) {
    const x = ox + (page.x0 + page.x1) / 2;
    const y = oy + (page.y0 + page.y1) / 2;
    // A page entirely off screen has nothing to say; the margin is a page's
    // own size at worst, so this only skips what could not be reached.
    if (x < left - 400 || x > left + width + 400) continue;
    if (y < top - 400 || y > top + height + 400) continue;
    // 56 is the ceiling, not a target: the number only gets smaller when the
    // page cannot hold it. Height first, then the measured width.
    const size = Math.max(
      1,
      Math.min(PAGE_NUMBER_PX, Math.floor((page.y1 - page.y0) * PAGE_NUMBER_FIT_ROOM)),
    );
    if (size !== sized) {
      sized = size;
      ctx.font = fontString(stack, size, false);
    }
    const label = view.pageLabel(page.number);
    const room = (page.x1 - page.x0) * PAGE_NUMBER_FIT_ROOM;
    const drawn = ctx.measureText(label).width;
    if (drawn > room) {
      const fitted = Math.max(1, Math.floor((size * room) / drawn));
      if (fitted !== sized) {
        sized = fitted;
        ctx.font = fontString(stack, fitted, false);
      }
    }
    ctx.fillText(label, x, y);
  }
  ctx.restore();
}

/**
 * The page breaks themselves: a dashed rule for a break the paper makes, a
 * solid one for a break somebody placed.
 *
 * Both run the full height or width of the print area — a break is a line
 * across the page, not a mark on the cell it happens to land beside.
 */
export function paintPageBreaks(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
  page: PageRect,
): void {
  const breaks = view.pageBreaks;
  if (!breaks) return;
  const left = view.headerW;
  const top = view.headerH;
  const width = view.width - view.headerW;
  const height = view.height - view.headerH;

  ctx.save();
  ctx.beginPath();
  ctx.rect(left, top, width, height);
  ctx.clip();
  ctx.strokeStyle = PAGE_BREAK_INK;

  const line = (manual: boolean, draw: () => void) => {
    ctx.lineWidth = manual ? 3 : 2;
    ctx.setLineDash(manual ? [] : PAGE_BREAK_DASH);
    ctx.beginPath();
    draw();
    ctx.stroke();
  };

  for (const breakLine of breaks.cols) {
    const x = ox + breakLine.at;
    if (x < left - 4 || x > left + width + 4) continue;
    // Excel's rule covers the boundary pixel and one to its left: a 2px line
    // measured at the I column's edge sits at 651–652 with the edge at 652.
    const at = x + (breakLine.manual ? 0.5 : 0);
    line(breakLine.manual, () => {
      ctx.moveTo(at, page.y0);
      ctx.lineTo(at, page.y1);
    });
  }
  for (const breakLine of breaks.rows) {
    const y = oy + breakLine.at;
    if (y < top - 4 || y > top + height + 4) continue;
    const at = y + (breakLine.manual ? 0.5 : 0);
    line(breakLine.manual, () => {
      ctx.moveTo(page.x0, at);
      ctx.lineTo(page.x1, at);
    });
  }
  ctx.restore();
}

/**
 * The print area's box, drawn into the pane rather than by the one DOM overlay
 * the ordinary view uses. That overlay is positioned from the scroller's own
 * offset, and in a split each pane has a scroll of its own — left where it was,
 * the box stayed put while the cells under it moved.
 */
export function paintPrintArea(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  ox: number,
  oy: number,
): void {
  const area = view.printArea;
  if (!area) return;
  const left = view.headerW;
  const top = view.headerH;
  const width = view.width - view.headerW;
  const height = view.height - view.headerH;

  ctx.save();
  ctx.beginPath();
  ctx.rect(left, top, width, height);
  ctx.clip();

  const x0 = ox + (view.cols.offsets[area.col] ?? 0);
  const x1 = ox + (view.cols.offsets[area.col + area.cols] ?? view.cols.total);
  const firstRow = view.displayOfRow(area.row);
  const lastRow = view.displayOfRow(area.row + area.rows);
  const y0 = oy + (firstRow >= 0 ? (view.rows.offsets[firstRow] ?? 0) : 0);
  const y1 =
    oy + (lastRow >= 0 ? (view.rows.offsets[lastRow] ?? view.rows.total) : view.rows.total);

  ctx.strokeStyle = PRINT_AREA_INK;
  ctx.lineWidth = PRINT_AREA_LINE;
  ctx.setLineDash([]);
  ctx.strokeRect(
    x0 - PRINT_AREA_INSIDE,
    y0 - PRINT_AREA_INSIDE,
    Math.max(0, x1 - x0),
    Math.max(0, y1 - y0),
  );
  ctx.restore();
}

/**
 * Paints a block's background inside the print area, leaving whatever part of it
 * lies outside under `paintBase`'s flood. The split matters for a block that
 * straddles the boundary — a Center-Across run of sixty cells starts inside the
 * page and ends outside it. Asking "is this block outside?" once, of its anchor,
 * painted the whole run in the anchor's own fill and left the tail looking like
 * a normal filled cell where Excel's preview shows the page edge.
 */
export function fillBlock(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  page: PageRect | null,
  x: number,
  y: number,
  w: number,
  h: number,
  fillColor: string | null,
  pattern: CellPattern | null,
): void {
  if (!page) {
    if (pattern) paintPattern(ctx, view, x, y, w, h, pattern);
    else if (fillColor) fill(ctx, x, y, w, h, fillColor);
    return;
  }
  // Nothing is shaded here: `paintBase` already flooded the cell area with the
  // same ink and cut the page back out of it, so the part of this block that
  // lies outside the page is that colour already. Shading the block and then
  // painting the page's part over it left the ink along the block's own edges —
  // at a fractional zoom the two fills cover the edge pixel only partly, and the
  // 160-grey under the white came back as #E7E7E7 rules around every merged
  // region on the sheet. See the print-area entry in `ooxml-inventory.md`.
  const ix = Math.max(x, page.x0);
  const iy = Math.max(y, page.y0);
  const ix1 = Math.min(x + w, page.x1);
  const iy1 = Math.min(y + h, page.y1);
  if (ix1 > ix && iy1 > iy) {
    if (pattern) paintPattern(ctx, view, ix, iy, ix1 - ix, iy1 - iy, pattern);
    else fill(ctx, ix, iy, ix1 - ix, iy1 - iy, fillColor ?? view.theme.background);
  }
}
