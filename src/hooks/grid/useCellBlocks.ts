import { useCallback, useEffect, useRef, useState, type RefObject } from "react";

import type { GridView } from "@/lib/render/gridView";
import type { Cell } from "@/lib/data/excel";
import { SEP, blockPrefix, getCells } from "@/lib/data/excel";
import { BLOCK_COLS, BLOCK_ROWS, type Extent } from "@/lib/core/gridMetrics";
import type { SheetRef } from "@/hooks/grid/gridShared";

export interface UseCellBlocksOptions {
  sheetRef: SheetRef;
  /** The workbook's read count: a different one is a different set of cells. */
  revision: number;
  /** The sheet's used extent, past which there is nothing to fetch. */
  sheetExtent: Extent;
}

export interface CellBlocks {
  /** The blocks read so far, keyed by `blockPrefix` + row + SEP + col. */
  cache: RefObject<Map<string, Cell[][]>>;
  /** Bumped when a block lands, so the pass that paints runs again. */
  version: number;
  /** The cell at a sheet coordinate, or null when its block was never read. */
  cellAt: (row: number, col: number) => Cell | null;
  /** The block holding a cell, or null when it was never fetched. */
  blockAt: (row: number, col: number) => Cell[][] | null;
  /** Reads the block holding a cell the text pass had to look at but never got. */
  needBlock: (row: number, col: number) => void;
  /** Fetches whatever blocks the view needs and does not already have. */
  ensureBlocks: (view: GridView) => void;
}

/**
 * The cells of the open sheet, read a block at a time and held until the sheet
 * or the workbook changes.
 *
 * The cache and the fetches that fill it live together here because they share
 * one key (workbook, sheet, block) and one lifetime: a workbook read again is
 * another workbook wearing the same path, so everything read from the old one
 * is dropped before the next paint can show it.
 */
export function useCellBlocks({
  sheetRef,
  revision,
  sheetExtent: { rows: sheetRowCount, cols: sheetColCount },
}: UseCellBlocksOptions): CellBlocks {
  const { path, sheet } = sheetRef;
  const cache = useRef(new Map<string, Cell[][]>());
  /** The revision the blocks in `cache` were read at, for a workbook re-read. */
  const cachedRevision = useRef(revision);
  const pending = useRef(new Set<string>());
  const [version, setVersion] = useState(0);

  /**
   * A workbook that has been read again is another workbook wearing the same
   * path, so the blocks fetched from the old one are dropped before the sheet
   * is asked for. The next paint finds them missing and fetches them — the
   * fetcher runs off the view, and the view is what it has either way.
   */
  useEffect(() => {
    if (cachedRevision.current === revision) return;
    cachedRevision.current = revision;
    for (const key of [...cache.current.keys()]) {
      if (key.startsWith(`${path}${SEP}`)) cache.current.delete(key);
    }
  }, [revision, path]);

  /**
   * Reads one block into the cache and repaints once it lands. Shared by the
   * window's fetcher and by `needBlock`, which the text pass calls while it
   * walks left along a row's overflow and runs out of fetched cells.
   */
  const fetchBlock = useCallback(
    (blockRow: number, blockCol: number) => {
      const key = `${blockPrefix(path, sheet)}${blockRow}${SEP}${blockCol}`;
      if (cache.current.has(key) || pending.current.has(key)) return;
      pending.current.add(key);
      getCells(sheetRef, {
        row: blockRow * BLOCK_ROWS,
        col: blockCol * BLOCK_COLS,
        rows: BLOCK_ROWS,
        cols: BLOCK_COLS,
      })
        .then((data) => {
          cache.current.set(key, data);
          setVersion((n) => n + 1);
        })
        .catch(() => {
          cache.current.set(key, []);
        })
        .finally(() => pending.current.delete(key));
    },
    [path, sheet, sheetRef],
  );

  /** Reads the block holding a cell the text pass had to look at but was never given. */
  const needBlock = useCallback(
    (row: number, col: number) =>
      fetchBlock(Math.floor(row / BLOCK_ROWS), Math.floor(col / BLOCK_COLS)),
    [fetchBlock],
  );

  /**
   * Fetches whatever blocks the window needs and does not already have.
   *
   * Called from the paint pass rather than from an effect, and that is the
   * point: the scroll offset lives in a ref, so nothing about the grid
   * changes identity when it moves — an effect keyed on the shape of the view
   * never re-ran on a scroll, so every row past the first screenful stayed
   * blank no matter how far down you went.
   */
  const ensureBlocks = useCallback(
    (view: GridView) => {
      const firstCol = Math.floor(view.colStart / BLOCK_COLS);
      const lastCol = Math.floor(Math.max(view.colStart, view.colEnd - 1) / BLOCK_COLS);
      /**
       * Past the used range there is nothing to fetch.
       *
       * Every cell out there is blank and the formatting stops there too, so a
       * block beyond it is a round trip carrying a block's worth of cells to
       * learn nothing. That trip is not free even so: its reply renders the
       * grid again, and it is asked for on exactly the frame the view runs off
       * the end of the data into the blank area — which is where the scroll
       * visibly slowed down. The blank area needs no data.
       */
      const lastUsedCol = Math.ceil(sheetColCount / BLOCK_COLS) - 1;
      const lastUsedRow = Math.ceil(sheetRowCount / BLOCK_ROWS) - 1;
      const needed = new Set<string>();
      for (let display = view.rowStart; display < view.rowEnd; display += 1) {
        const sheetRow = view.sheetRowOf(display);
        if (sheetRow < 0) continue;
        const block = Math.floor(sheetRow / BLOCK_ROWS);
        if (block > lastUsedRow) continue;
        for (let bc = firstCol; bc <= lastCol && bc <= lastUsedCol; bc += 1) {
          needed.add(`${block}${SEP}${bc}`);
        }
      }

      for (const key of needed) {
        const [rawRow, rawCol] = key.split(SEP);
        fetchBlock(Number(rawRow), Number(rawCol));
      }
    },
    [fetchBlock, sheetColCount, sheetRowCount],
  );

  const cellAt = useCallback(
    (row: number, col: number): Cell | null => {
      const br = Math.floor(row / BLOCK_ROWS);
      const bc = Math.floor(col / BLOCK_COLS);
      const block = cache.current.get(`${blockPrefix(path, sheet)}${br}${SEP}${bc}`);
      if (!block) return null;
      return block[row - br * BLOCK_ROWS]?.[col - bc * BLOCK_COLS] ?? null;
    },
    [path, sheet],
  );

  const blockAt = useCallback(
    (row: number, col: number): Cell[][] | null =>
      cache.current.get(
        `${blockPrefix(path, sheet)}${Math.floor(row / BLOCK_ROWS)}${SEP}${Math.floor(col / BLOCK_COLS)}`,
      ) ?? null,
    [path, sheet],
  );

  return { cache, version, cellAt, blockAt, needBlock, ensureBlocks };
}
