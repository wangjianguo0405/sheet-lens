import { useCallback, useEffect, useRef } from "react";
import type { PaintLayers } from "@/lib/render/gridView";

import { copyRich } from "@/lib/ui/clipboard";
import { MAX_COL, MAX_ROW } from "@/lib/core/column";
import { copyHtml } from "@/lib/ui/copyHtml";
import {
  getCells,
  type Cell,
  type MergeRect,
  type RichRun,
  type SheetLayout,
} from "@/lib/data/excel";
import { areasOf, type Area, type CopySource, type Selection } from "@/lib/model/selection";
import type { Extent } from "@/lib/core/gridMetrics";
import type { HiddenLines, SheetLookups, SheetRef } from "@/hooks/grid/gridShared";

export interface UseGridClipboardOptions {
  /** Asks for a frame, so the marquee starts or stops crawling at once. */
  schedule: (layers: PaintLayers) => void;
  selection: Selection;
  lookups: SheetLookups;
  sheetRef: SheetRef;
  /** The sheet's used extent, which a whole-row/column copy stops at. */
  sheetExtent: Extent;
  layout: SheetLayout | null;
  /** Rows a filter has taken out of the view; Excel leaves them out of the text. */
  unshownRows: ReadonlySet<number>;
  hidden: Pick<HiddenLines, "cols">;
  fontFamily: string | null;
  fontSize: number;
}

/**
 * Ctrl+C and the marquee that says it happened.
 *
 * The clipboard text is Excel's own layout: cells joined by tabs, rows by
 * newlines, and rows or columns that are not on screen left out entirely. The
 * marquee is the only sign a viewer's copy left — Excel's is silent too — and
 * it stays on the sheet the copy came from until Escape or the next copy.
 */
export function useGridClipboard({
  schedule,
  selection,
  lookups: { cellAt, styleAt, mergeAt },
  sheetRef,
  sheetExtent: { rows: sheetRowCount, cols: sheetColCount },
  layout,
  unshownRows,
  hidden: { cols: hiddenCols },
  fontFamily,
  fontSize,
}: UseGridClipboardOptions) {
  const { path, sheet } = sheetRef;
  /**
   * The copy marquee's crawl: one dash-width every so often, which is about the
   * speed Excel's own ants move at. Slow enough that the overlay pass is not
   * repainted for nothing, quick enough to read as movement rather than a dash.
   */
  const ANTS_MS = 60;
  const ANTS_STEP = 2;

  /**
   * What Ctrl+C took, and which sheet it came from.
   *
   * Excel's copy is otherwise silent — no dialog, no flash — so this marquee is
   * the only sign it worked, and it stays until Escape or the next copy, on the
   * sheet it came from rather than on whichever sheet is showing.
   */
  const copiedRef = useRef<CopySource | null>(null);
  /** How far the marquee's dashes have crawled, walked by the timer below. */
  const antsRef = useRef(0);
  const antsTimer = useRef(0);

  // The crawl is what makes a copy read as a copy, so its timer is the grid's
  // to stop: a grid that goes away takes the interval with it.
  useEffect(
    () => () => {
      window.clearInterval(antsTimer.current);
    },
    [],
  );

  /**
   * Marks what Ctrl+C just took, and keeps its marquee crawling until it is
   * taken away again.
   *
   * The crawl is what makes it read as a copy rather than as one more border,
   * so the timer starts and stops with the marquee instead of running for the
   * life of the grid.
   */
  const markCopied = useCallback(
    (next: CopySource | null) => {
      copiedRef.current = next;
      window.clearInterval(antsTimer.current);
      antsTimer.current = 0;
      if (next) {
        antsTimer.current = window.setInterval(() => {
          antsRef.current += ANTS_STEP;
          schedule("overlay");
        }, ANTS_MS);
      }
      schedule("overlay");
    },
    [schedule],
  );

  /**
   * Escape takes the marquee away, which is the other half of what a copy means:
   * one that is over looks different from one that still stands.
   *
   * On `window`, like Ctrl+A, and not in the viewport's own handler, because the
   * grid is not necessarily where the focus is by then: writing the clipboard can
   * leave it on the body, and clicking a toolbar button does the same. A field
   * keeps its own Escape — there it belongs to what the user is typing.
   */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      const target = event.target as HTMLElement | null;
      if (target?.closest("input, textarea, [contenteditable]")) return;
      markCopied(null);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [markCopied]);

  /**
   * Ctrl+C: the selection's text, laid out the way Excel's clipboard text is.
   *
   * Each block contributes its cells row by row, and the rows are put together
   * by their number on the sheet: cells sharing a row are joined by tabs in
   * column order, and one row follows another. Rows and columns that are not on
   * screen — hidden, or taken out by a filter — never reach the text: Excel's
   * own text copy leaves them out even from an ordinary copy, with no line and
   * no gap left behind. Cells that are not selected take no place either, so
   * what is left reads as the same compact table Excel would have put on the
   * clipboard.
   */
  const copySelection = useCallback(async () => {
    /** One cell of a copied row, by its column on the sheet. */
    type CopyCell = { col: number; text: string };
    /** One row of one block, and the box the block's marquee is drawn around. */
    type CopyRow = { row: number; cells: CopyCell[] };
    const take = async (area: Area): Promise<{ rows: CopyRow[]; rect: MergeRect }> => {
      const blockRows = (block: Cell[][], row: number, col: number): CopyRow[] =>
        block
          .map((line, index) => ({
            row: row + index,
            cells: line
              .map((cell, offset) => ({ col: col + offset, text: cell?.text ?? "" }))
              .filter((cell) => !hiddenCols.has(cell.col)),
          }))
          .filter((line) => !unshownRows.has(line.row) && line.cells.length > 0);

      if (area.kind === "cell") {
        const hidden = unshownRows.has(area.row) || hiddenCols.has(area.col);
        return {
          rows: hidden
            ? []
            : [
                {
                  row: area.row,
                  cells: [{ col: area.col, text: cellAt(area.row, area.col)?.text ?? "" }],
                },
              ],
          rect: { row: area.row, col: area.col, rows: 1, cols: 1 },
        };
      }
      // A whole row or column reaches the sheet's edge, but only the used part
      // can carry text — Excel asks that much of the sheet too — so the fetch
      // stops there while the marquee still rings the whole run.
      if (area.kind === "row") {
        const rows = Math.min(area.rows, Math.max(1, sheetRowCount - area.row));
        const cols = Math.max(1, sheetColCount);
        const block = await getCells(sheetRef, { row: area.row, col: 0, rows, cols });
        return {
          rows: blockRows(block, area.row, 0),
          rect: { row: area.row, col: 0, rows: area.rows, cols },
        };
      }
      if (area.kind === "column") {
        const rows = Math.max(1, sheetRowCount);
        const cols = Math.min(area.cols, Math.max(1, sheetColCount - area.col));
        const block = await getCells(sheetRef, { row: 0, col: area.col, rows, cols });
        return {
          rows: blockRows(block, 0, area.col),
          rect: { row: 0, col: area.col, rows, cols: area.cols },
        };
      }
      // Alt+; can leave a block that reaches the sheet's own edge — `C4:XFD4`,
      // `A1:A1048576` — and the fetch stops at the used part for the same
      // reason. The marquee still rings the whole block.
      const rows =
        area.row + area.rows >= MAX_ROW ? Math.max(1, sheetRowCount - area.row) : area.rows;
      const cols =
        area.col + area.cols >= MAX_COL ? Math.max(1, sheetColCount - area.col) : area.cols;
      const block = await getCells(sheetRef, { row: area.row, col: area.col, rows, cols });
      return {
        rows: blockRows(block, area.row, area.col),
        rect: { row: area.row, col: area.col, rows: area.rows, cols: area.cols },
      };
    };

    let parts: { rows: CopyRow[]; rect: MergeRect }[];
    try {
      parts = await Promise.all(areasOf(selection).map(take));
    } catch {
      // Nothing sensible to do if the backend is gone; leave the clipboard be.
      return;
    }
    const lines = new Map<number, CopyCell[]>();
    for (const part of parts) {
      for (const line of part.rows) {
        const group = lines.get(line.row);
        if (group) group.push(...line.cells);
        else lines.set(line.row, [...line.cells]);
      }
    }
    const rows = [...lines.entries()]
      .sort(([a], [b]) => a - b)
      .map(([row, cells]) => ({ row, cells: cells.sort((a, b) => a.col - b.col) }));
    const text = rows.map((row) => row.cells.map((cell) => cell.text).join("\t")).join("\n");
    const rich = new Map<string, RichRun[]>();
    for (const cell of layout?.richCells ?? []) {
      rich.set(`${cell.row}:${cell.col}`, cell.runs);
    }
    const html = copyHtml({
      rows,
      styleAt,
      mergeAt,
      runsAt: (row, col) => rich.get(`${row}:${col}`) ?? null,
      fontDefaults: { defaultFamily: fontFamily, defaultSizePx: fontSize },
    });
    // The marquee only follows a copy that took, so it never claims a write
    // that the clipboard refused.
    if (await copyRich(text, html)) {
      markCopied({ path, sheet, rects: parts.map((part) => part.rect) });
    }
  }, [
    selection,
    cellAt,
    sheetRef,
    path,
    sheet,
    sheetRowCount,
    sheetColCount,
    layout,
    unshownRows,
    hiddenCols,
    styleAt,
    mergeAt,
    fontFamily,
    fontSize,
    markCopied,
  ]);

  return { copiedRef, antsRef, copySelection };
}
