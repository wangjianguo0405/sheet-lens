import {
  useCallback,
  useEffect,
  useRef,
  type Dispatch,
  type RefObject,
  type SetStateAction,
} from "react";

import type { GridView } from "@/lib/render/gridView";
import { cellFontStack, fontString, layoutLines } from "@/lib/render/canvasText";
import { SEP, blockPrefix, sheetIdentity, type Cell, type SheetLayout } from "@/lib/data/excel";
import {
  BLOCK_COLS,
  BLOCK_ROWS,
  CELL_PAD_LEFT,
  CELL_PAD_RIGHT,
  LINE_HEIGHT,
  MAX_COL_W,
  estimateWidth,
  spanAt,
  type Extent,
} from "@/lib/core/gridMetrics";
import type { HiddenLines, SheetLookups, SheetRef } from "@/hooks/grid/gridShared";

export interface UseGridSizingOptions {
  onEdit?: () => void;
  sheetRef: SheetRef;
  /** The blocks read so far; a fit is worked out from what has been read. */
  cache: RefObject<Map<string, Cell[][]>>;
  fontFamily: string | null;
  fontSize: number;
  cols: GridView["cols"];
  lookups: Pick<SheetLookups, "styleAt" | "mergeAt">;
  /** The workbook's own default row height, the floor of every fit. */
  baseRowH: number;
  /** The sheet's default column width, which an empty column fits to. */
  baseColW: number;
  layout: SheetLayout | null;
  layoutSheet: string | null;
  /** The workbook+sheet whose sizes are in state; null until they are seeded. */
  seeded: RefObject<string | null>;
  /** Bumped as blocks land, so a row measured before its columns arrived is measured again. */
  version: number;
  sheetExtent: Extent;
  hidden: Pick<HiddenLines, "rows">;
  rowOverrides: Map<number, number>;
  /** The reader's own sizes: the sets that mark which are theirs, and their setters. */
  writes: {
    touchedCols: RefObject<Set<number>>;
    touchedRows: RefObject<Set<number>>;
    setColOverrides: Dispatch<SetStateAction<Map<number, number>>>;
    setRowOverrides: Dispatch<SetStateAction<Map<number, number>>>;
    setAutoRowH: Dispatch<SetStateAction<Map<number, number>>>;
  };
}

/**
 * Fitting columns and rows to their text, and the automatic row fit that runs
 * as a sheet's blocks arrive. Everything is measured from the blocks already
 * read, so a fit describes what the reader can see rather than a sheet nobody
 * has paged through.
 */
export function useGridSizing({
  onEdit,
  sheetRef: { path, sheet },
  cache,
  fontFamily,
  fontSize,
  cols,
  lookups: { styleAt, mergeAt },
  baseColW,
  baseRowH,
  layout,
  layoutSheet,
  seeded,
  version,
  sheetExtent: { rows: sheetRowCount, cols: sheetColCount },
  hidden: { rows: hiddenRows },
  rowOverrides,
  writes: { touchedCols, touchedRows, setColOverrides, setRowOverrides, setAutoRowH },
}: UseGridSizingOptions) {
  /** The blocks `autoRowH` has already been worked out from. */
  const fittedBlocks = useRef(new Set<string>());
  /** The layout the marks above belong to, so a re-read's layout is measured again. */
  const fittedLayout = useRef<SheetLayout | null>(null);

  // A sheet switch fits its own rows from scratch.
  useEffect(() => {
    fittedBlocks.current.clear();
  }, [sheet]);

  /** Sizes a column to the widest text currently loaded for it. */
  const autofitColumn = (index: number) => {
    onEdit?.();
    let widest = 0;
    let found = false;
    const mine = blockPrefix(path, sheet);
    for (const [key, block] of cache.current) {
      if (!key.startsWith(mine)) continue;
      const [, rawCol] = key.slice(mine.length).split(SEP);
      const blockColStart = Number(rawCol) * BLOCK_COLS;
      if (index < blockColStart || index >= blockColStart + BLOCK_COLS) continue;
      const local = index - blockColStart;
      for (const row of block) {
        const text = row[local]?.text;
        if (text) {
          found = true;
          widest = Math.max(widest, estimateWidth(text));
        }
      }
    }
    // Excel's AutoFit leaves an empty column at the sheet's default width
    // rather than collapsing it.
    const width = found ? Math.ceil(widest) : baseColW;
    touchedCols.current.add(index);
    setColOverrides((prev) => new Map(prev).set(index, Math.min(MAX_COL_W, width)));
  };

  /**
   * How tall each of `indices` comes to once its text is wrapped, and how many
   * lines the tallest cell takes — the same bargain `autofitColumn` strikes
   * sideways, and drawn from the same loaded blocks, so a row is fitted to what
   * has been read rather than to a sheet nobody has paged through. A cell that
   * does not wrap is one line however long it is, and no row goes below the
   * workbook's own default.
   */
  const measureRowHeights = useCallback(
    (indices: Iterable<number>): Map<number, { px: number; lines: number }> => {
      const wanted = new Set(indices);
      const tallest = new Map<number, { px: number; lines: number }>();
      const mine = blockPrefix(path, sheet);
      for (const [key, block] of cache.current) {
        if (!key.startsWith(mine)) continue;
        const [rawRow] = key.slice(mine.length).split(SEP);
        const blockRowStart = Number(rawRow) * BLOCK_ROWS;
        for (let local = 0; local < block.length; local += 1) {
          const row = blockRowStart + local;
          if (!wanted.has(row)) continue;
          const cells = block[local];
          if (!cells) continue;
          for (let col = 0; col < cells.length; col += 1) {
            const text = cells[col]?.text;
            if (!text) continue;
            // Excel never fits a row to a merged cell's text — AutoFit skips
            // merged cells, and a file that leaves the row height to Excel
            // still shows the default with the text clipped — so a merge takes
            // no part in the automatic height. Fitting its whole text into the
            // anchor's row would stretch one row of a five-row merge.
            if (mergeAt(row, col)) continue;
            const style = styleAt(row, col);
            const sizePx = style?.sizePx ?? fontSize;
            const font = fontString(
              cellFontStack(style?.family ?? null, fontFamily),
              sizePx,
              style?.bold ?? false,
              style?.italic ?? false,
            );
            // The cell's own width, not a merge's: the text wraps where Excel
            // draws it, which is inside this one cell.
            const width = spanAt(cols.offsets, col);
            const lines = layoutLines(
              font,
              text,
              width - CELL_PAD_LEFT - CELL_PAD_RIGHT,
              style?.wrap ?? false,
            );
            const px = lines.length * sizePx * LINE_HEIGHT;
            const seen = tallest.get(row);
            if (!seen || px > seen.px) tallest.set(row, { px, lines: lines.length });
          }
        }
      }
      for (const row of wanted) {
        const seen = tallest.get(row);
        tallest.set(row, { px: Math.max(seen?.px ?? 0, baseRowH), lines: seen?.lines ?? 1 });
      }
      return tallest;
    },
    [baseRowH, cache, cols, styleAt, mergeAt, path, sheet, fontFamily, fontSize],
  );

  /** Sizes each of `indices` to that height, as a choice of the reader's. */
  const autofitRows = (indices: number[]) => {
    onEdit?.();
    const tallest = measureRowHeights(indices);
    for (const row of tallest.keys()) touchedRows.current.add(row);
    setRowOverrides((prev) => {
      const map = new Map(prev);
      for (const [row, measured] of tallest) map.set(row, Math.ceil(measured.px));
      return map;
    });
  };

  /**
   * Fits the rows the file gave no height to, the way Excel fits them as it
   * opens a sheet: a row of wrapped text grows until all of it shows. Measured
   * from the blocks as they arrive — a row whose other columns are still
   * loading is measured again when they land — and never over the file's own
   * height or one the reader has set.
   */
  useEffect(() => {
    if (!layout || layoutSheet !== sheetIdentity(path, sheet)) return;
    if (seeded.current !== sheetIdentity(path, sheet)) return;
    // A layout that arrives as another object is the workbook read again: the
    // text may wrap differently now, so every loaded block is measured afresh.
    // Without this the fit marks outlive the heights they describe, and a
    // reload leaves the rows the file gave no height to back at the default.
    if (fittedLayout.current !== layout) {
      fittedLayout.current = layout;
      fittedBlocks.current.clear();
    }
    const prefix = blockPrefix(path, sheet);
    // A column the reader widens or narrows changes where the text wraps, so
    // the blocks are measured again under a width they have not been seen at.
    // The sheet's own columns only: the blank area past them grows as the view
    // scrolls and would otherwise look like a change of width.
    const widths = cols.offsets[sheetColCount] ?? 0;
    const stale: number[] = [];
    for (const key of cache.current.keys()) {
      if (!key.startsWith(prefix)) continue;
      const fitted = `${key}@${widths}`;
      if (fittedBlocks.current.has(fitted)) continue;
      fittedBlocks.current.add(fitted);
      const [rawRow] = key.slice(prefix.length).split(SEP);
      const start = Number(rawRow) * BLOCK_ROWS;
      for (let local = 0; local < BLOCK_ROWS; local += 1) {
        const row = start + local;
        if (row >= sheetRowCount) break;
        if (hiddenRows.has(row) || rowOverrides.has(row)) continue;
        // A height in the file is the file's answer, and nothing here overrides it.
        if (layout.rowHeightsPx[String(row)] !== undefined) continue;
        stale.push(row);
      }
    }
    if (stale.length === 0) return;
    const fitted = measureRowHeights(stale);
    setAutoRowH((prev) => {
      let next: Map<number, number> | null = null;
      for (const [row, measured] of fitted) {
        // The workbook's default height already holds one line of text.
        if (measured.lines < 2) continue;
        const px = Math.ceil(measured.px);
        if (prev.get(row) === px) continue;
        next ??= new Map(prev);
        next.set(row, px);
      }
      return next ?? prev;
    });
  }, [
    version,
    cache,
    layout,
    layoutSheet,
    path,
    sheet,
    sheetRowCount,
    hiddenRows,
    rowOverrides,
    cols,
    sheetColCount,
    measureRowHeights,
    seeded,
    setAutoRowH,
  ]);

  return { autofitColumn, autofitRows };
}
