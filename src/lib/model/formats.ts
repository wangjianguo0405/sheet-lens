/**
 * The formatting the reader applies from the ribbon.
 *
 * None of it is written back to the workbook: this is a viewer, so a changed
 * font or alignment is a lens laid over the file, and it lives only as long as
 * the tab holding it — the same rule the review marks follow.
 */
import type { AutoFilter, CellStyle } from "@/lib/data/excel";
import type { CellRect } from "@/lib/core/geometry";
import type { Extent } from "@/lib/core/gridMetrics";
import { areasOf, type Area, type SelectionTarget } from "@/lib/model/selection";

/** The fields the ribbon can lay over a cell's own style. */
export type CellFormat = Partial<
  Pick<
    CellStyle,
    | "family"
    | "sizePx"
    | "bold"
    | "italic"
    | "underline"
    | "strike"
    | "horizontal"
    | "vertical"
    | "wrap"
    | "color"
  >
>;

/** One run of the reader's text colour: characters `[from, to)` of the value. */
export interface TextColorRun {
  from: number;
  to: number;
  color: string;
}

/**
 * One cell's characters `[from, to)` — what a character-level format acts on.
 * Only text colour uses it today; a whole-cell fill is a mark over the
 * selection instead, which is a cell range rather than a character range.
 */
export interface CharRange {
  row: number;
  col: number;
  from: number;
  to: number;
}

/** One cell's overlay, keyed off the sheet and the cell. */
export type Formats = Map<string, CellFormat>;

/** The reader's text colours, by cell, as character ranges rather than rules. */
export type TextColors = Map<string, TextColorRun[]>;

/** What the ribbon shows for the active cell. */
export interface ActiveCellStyle {
  style: CellStyle | null;
  /** The family actually drawn: the cell's own, or the workbook's default. */
  family: string | null;
  /** The size actually drawn, in pixels. */
  sizePx: number;
}

/** How many rows a filter leaves showing, and how many its range has. */
export interface FilterCount {
  shown: number;
  total: number;
}

/**
 * The reader's filter decision for one sheet: an area they added from the
 * ribbon, or a clearing of the one the file carries. `area` is ignored when
 * `off` is true.
 */
export interface FilterPane {
  area: AutoFilter | null;
  off: boolean;
}

/**
 * What a cell with no style of its own looks like before the overlay arrives.
 * The paint pass reads every field optionally, so this only has to be the
 * style the way the file would have written an empty one.
 */
export const PLAIN_STYLE: CellStyle = {
  horizontal: null,
  vertical: null,
  indent: 0,
  wrap: false,
  shrink: false,
  bold: false,
  italic: false,
  strike: false,
  underline: null,
  sizePx: null,
  family: null,
  color: null,
  fill: null,
  border: null,
};

export function formatKey(sheet: string, row: number, col: number): string {
  // A NUL between the sheet and the cell, as the marks key theirs: a sheet name
  // may hold a colon, and the pair has to be unambiguous without one.
  return `${sheet}\u0000${row}:${col}`;
}

/**
 * The sizes, in points, Excel's two A buttons step through. A cell drawn at a
 * size the list does not carry lands on its neighbours, and the ends hold —
 * the buttons never take a font below the smallest or above the largest the
 * list names.
 */
const FONT_SIZE_STEPS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

/** The size one step up (`1`) or down (`-1`) from `sizePx`, still in pixels. */
export function stepFontSizePx(sizePx: number, direction: 1 | -1): number {
  // Points, as the size box shows them, so the steps land on whole sizes.
  const points = (sizePx * 3) / 4;
  const next =
    direction > 0
      ? FONT_SIZE_STEPS.find((size) => size > points + 0.001)
      : [...FONT_SIZE_STEPS].reverse().find((size) => size < points - 0.001);
  return next === undefined ? sizePx : (next * 4) / 3;
}

/** The cells an area covers, stopping at the data as the marks do. */
export function areaRect(area: Area, bounds: Extent): CellRect {
  const clampRows = (rows: number, row: number) =>
    Math.max(1, Math.min(rows, Math.max(0, bounds.rows - row)));
  const clampCols = (cols: number, col: number) =>
    Math.max(1, Math.min(cols, Math.max(0, bounds.cols - col)));
  switch (area.kind) {
    case "cell":
      return { row: area.row, col: area.col, rows: 1, cols: 1 };
    case "row":
      return {
        row: area.row,
        col: 0,
        rows: Math.min(area.rows, Math.max(1, bounds.rows)),
        cols: bounds.cols,
      };
    case "column":
      return {
        row: 0,
        col: area.col,
        rows: bounds.rows,
        cols: Math.min(area.cols, Math.max(1, bounds.cols)),
      };
    case "range":
      return {
        row: area.row,
        col: area.col,
        rows: clampRows(area.rows, area.row),
        cols: clampCols(area.cols, area.col),
      };
  }
}

/**
 * The overlays after laying `patch` over everything the selection covers, or
 * after taking the overlay off it when `patch` is null. Returns a new map, so
 * React sees a new value and repaints.
 */
export function formatSelection(
  formats: Formats,
  target: SelectionTarget,
  patch: CellFormat | null,
): Formats {
  const { sheet, selection, bounds } = target;
  const next = new Map(formats);
  for (const area of areasOf(selection)) {
    const { row, col, rows, cols } = areaRect(area, bounds);
    for (let r = row; r < row + rows; r += 1) {
      for (let c = col; c < col + cols; c += 1) {
        const key = formatKey(sheet, r, c);
        if (patch === null) next.delete(key);
        else next.set(key, { ...next.get(key), ...patch });
      }
    }
  }
  return next;
}

/** A cell's own style with the reader's overlay on top of it. */
export function withFormat(
  base: CellStyle | null,
  patch: CellFormat | undefined,
): CellStyle | null {
  if (!patch) return base;
  return { ...PLAIN_STYLE, ...base, ...patch };
}

/**
 * Cuts `runs` so that every character in `[from, to)` wears `color`, and the
 * rest keeps whatever it wore.
 *
 * Cut per character against what is already there rather than spliced from two
 * run lists, so painting the same word twice leaves neither the older colour
 * showing through a gap nor an entry per character piling up. A null colour is
 * "whatever the cell says", which is what takes a colour back off again.
 */
export function colorRange(
  runs: TextColorRun[],
  from: number,
  to: number,
  color: string | null,
): TextColorRun[] {
  if (to <= from) return runs;
  const edges = new Set<number>([from, to]);
  for (const run of runs) {
    edges.add(run.from);
    edges.add(run.to);
  }
  const sorted = [...edges].sort((a, b) => a - b);
  const out: TextColorRun[] = [];
  for (let i = 0; i + 1 < sorted.length; i += 1) {
    const a = sorted[i];
    const b = sorted[i + 1];
    if (b <= a) continue;
    const covering = runs.find((run) => run.from <= a && a < run.to);
    const value = a >= from && b <= to ? color : (covering?.color ?? null);
    if (value === null) continue;
    const last = out[out.length - 1];
    if (last && last.to === a && last.color === value) last.to = b;
    else out.push({ from: a, to: b, color: value });
  }
  return out;
}

/**
 * The value's runs with the reader's colours laid over the file's own — the
 * shape the painter and the field both read.
 *
 * The reader's ranges win: a stretch of text the reader coloured is drawn in
 * that colour whether or not the file gave it one.
 */
export function textRuns(
  fileRuns: { text: string; color: string | null }[] | null,
  own: TextColorRun[] | undefined,
  text: string,
): { text: string; color: string | null }[] | null {
  if (!own || own.length === 0) return fileRuns;
  // One run per character position, then recoloured by the reader's ranges:
  // text is short, and this is exact where merging two run lists is not.
  const colors: (string | null)[] = Array.from({ length: text.length }, () => null);
  if (fileRuns) {
    let at = 0;
    for (const run of fileRuns) {
      for (let i = 0; i < run.text.length; i += 1) {
        if (at + i < colors.length) colors[at + i] = run.color;
      }
      at += run.text.length;
    }
  }
  for (const run of own) {
    for (let i = run.from; i < Math.min(run.to, colors.length); i += 1) {
      colors[i] = run.color;
    }
  }
  const out: { text: string; color: string | null }[] = [];
  for (let i = 0; i < text.length; i += 1) {
    const last = out[out.length - 1];
    if (last && last.color === colors[i]) last.text += text[i];
    else out.push({ text: text[i], color: colors[i] });
  }
  return out;
}
