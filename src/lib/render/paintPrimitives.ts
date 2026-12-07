import type { GridView } from "@/lib/render/gridView";

export const FILTER_HEADER_PAD_RIGHT = 18;

/** Excel's note mark: a 6×6 pure-red triangle in the cell's top-right corner. */
export const NOTE_MARK = "#ff0000";

export const GUTTER_FONT_PX = 11;

/** Draw-space origin: sheet coordinates shifted by the scroll and the gutters. */
export function originX(view: GridView): number {
  return view.headerW - view.scrollLeft;
}
export function originY(view: GridView): number {
  return view.headerH - view.scrollTop;
}

/**
 * How many rectangles this module has filled. Counted rather than inferred,
 * because the surface pass walks the same cells whichever way the timings move:
 * what separates "resolving a cell's style and borders is expensive" from
 * "drawing them is expensive" is how much the pass actually drew, and dividing
 * its total time by one of those counts assumes the other is free.
 *
 * A snapshot delta, so the overlay's own fills do not land in the base pass.
 */
let fillRects = 0;

/**
 * The scale this pass draws at — `zoom × devicePixelRatio`, the factor the
 * canvas transform applies. `fill` snaps to it, so both entry points set it
 * from the transform they were handed before drawing anything.
 */
let paintScale = 1;

export function fill(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  color: string,
): void {
  if (w <= 0 || h <= 0) return;
  fillRects += 1;
  ctx.fillStyle = color;
  /**
   * Snapped to the device pixel grid, the way Excel's own drawing puts a fill
   * down. Two neighbouring fills that end and begin on the same fractional
   * edge each cover only part of that pixel, and whatever is underneath — the
   * white page, the grey outside it — comes through as a hairline. That is why
   * a band of filled cells at 125% reads as a grid of borders around them:
   * the row heights and column widths no longer land on whole pixels. Both
   * sides round the shared edge to the same pixel, so they meet instead.
   */
  const scale = paintScale;
  const x0 = Math.round(x * scale);
  const y0 = Math.round(y * scale);
  const x1 = Math.round((x + w) * scale);
  const y1 = Math.round((y + h) * scale);
  /**
   * At a fractional zoom a 1 px rule is narrower than the device pixel it
   * snaps into, and both of its edges round to the same pixel — which dropped
   * the rule outright. On a sheet left at 85% that ate whichever column or row
   * boundary happened to land there, so a table lost some of its rules and
   * kept the rest. A rectangle that asked for ink still leaves a pixel.
   */
  const dw = Math.max(1, x1 - x0);
  const dh = Math.max(1, y1 - y0);
  ctx.fillRect(x0 / scale, y0 / scale, dw / scale, dh / scale);
}

/**
 * A `#RRGGBB` colour mixed toward white, which is the light end of a data bar.
 * Measured off Excel's own render: the bar's right edge is about four fifths of
 * the way to white, whichever colour the rule names.
 */
export function lighten(hex: string, amount: number): string {
  if (hex.length !== 7) return hex;
  const channel = (at: number) => parseInt(hex.slice(at, at + 2), 16);
  const mix = (value: number) => Math.round(value + (255 - value) * amount);
  return `rgb(${mix(channel(1))}, ${mix(channel(3))}, ${mix(channel(5))})`;
}

/** A line as one filled rectangle — see the module note on why not a stroke. */
export function line(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  color: string,
): void {
  fill(ctx, x, y, w, h, color);
}

/** The scale the canvas transform applies, set before a pass draws. */
export function setPaintScale(ctx: CanvasRenderingContext2D): void {
  paintScale = ctx.getTransform().a || 1;
}

/** How many rectangles this module has filled so far. */
export function fillCount(): number {
  return fillRects;
}

/** Counts one more drawn rectangle, for the pattern painter's own fills. */
export function bumpFillCount(): void {
  fillRects += 1;
}
