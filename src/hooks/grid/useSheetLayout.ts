import { useCallback, useMemo } from "react";

import type { AutoFilter, SheetLayout } from "@/lib/data/excel";
import { buildMetrics, type Extent } from "@/lib/core/gridMetrics";
import type { HiddenOverride } from "@/lib/model/sheetView";
import {
  colOutline as buildColOutline,
  outlineGutter,
  rowOutline as buildRowOutline,
  withSessionOutline,
  type SessionOutline,
} from "@/lib/model/outline";

export interface UseSheetLayoutOptions {
  /** What the file says, before the reader touches it. */
  file: {
    layout: SheetLayout | null;
    /** The sheet's own extent, at least as far as the file reports it. */
    sheetExtent: Extent;
    baseColW: number;
    baseRowH: number;
  };
  /** What the reader has changed on this sheet. */
  session: {
    /** The rows a filter keeps, as applied; null when none is in force. */
    visibleRows: number[] | null;
    /** The filter in force — the ribbon's area, or the file's. */
    autoFilter: AutoFilter | null;
    /** What the reader has hidden or shown this session. */
    hiddenOverride: HiddenOverride;
    sessionOutline?: SessionOutline | null;
    colOverrides: Map<number, number>;
    rowOverrides: Map<number, number>;
    /** Heights fitted to the text, for the rows the file gave none. */
    autoRowH: Map<number, number>;
  };
  /** The blank area the scroller holds past the sheet, in rows and columns. */
  blank: { voidRows: number; voidCols: number };
}

/**
 * The sheet as the grid draws it: the merge rectangles, the display row → sheet
 * row mapping a filter makes, which rows and columns are hidden, the outline
 * bands, and the column/row metrics built from all of it.
 *
 * Everything here is worked out from the layout and the reader's own session
 * edits — nothing is measured off the screen. The paint pass and the hit test
 * both read the same `cols`/`rows`, so neither can disagree with the other
 * about where a line falls.
 */
export function useSheetLayout({
  file: {
    layout,
    sheetExtent: { rows: sheetRowCount, cols: sheetColCount },
    baseColW,
    baseRowH,
  },
  session: {
    visibleRows,
    autoFilter,
    hiddenOverride,
    sessionOutline,
    colOverrides,
    rowOverrides,
    autoRowH,
  },
  blank: { voidRows, voidCols },
}: UseSheetLayoutOptions) {
  const merges = useMemo(() => {
    const raw = layout?.merges ?? [];
    const out = [];
    for (const merge of raw) {
      if (merge.row >= sheetRowCount || merge.col >= sheetColCount) continue;
      out.push({
        row: merge.row,
        col: merge.col,
        rows: Math.min(merge.rows, sheetRowCount - merge.row),
        cols: Math.min(merge.cols, sheetColCount - merge.col),
      });
    }
    return out;
  }, [layout, sheetRowCount, sheetColCount]);

  const displayRows = useMemo(() => {
    if (!visibleRows) return null;
    if (!autoFilter) return visibleRows;
    // A filter hides rows inside its range and nothing else: the sheet's own
    // rows above the header stay, and so do the ones below the range, which
    // are not the table's to hide — a document with a note under its table
    // keeps the note.
    const headerRow = autoFilter.row;
    const above = Array.from({ length: headerRow + 1 }, (_, index) => index);
    const firstBelow = headerRow + autoFilter.rows;
    const below = Array.from(
      { length: Math.max(0, sheetRowCount - firstBelow) },
      (_, index) => firstBelow + index,
    );
    return [...above, ...visibleRows.filter((row) => row > headerRow), ...below];
  }, [visibleRows, autoFilter, sheetRowCount]);

  const rowView = useMemo(() => {
    if (!displayRows) return null;
    const index = new Map<number, number>();
    displayRows.forEach((sheetRow, display) => index.set(sheetRow, display));
    return { rows: displayRows, index };
  }, [displayRows]);

  /**
   * The rows and columns the sheet hides. Excel draws none of them and skips
   * the number, so the gap is the only sign it gives; both take no room at
   * all, which is what puts everything after them where Excel has it.
   *
   * Rows inside an autofilter's range are the exception when the file carries
   * filter criteria: Excel stores the rows its filter hides as `hidden="1"`,
   * but that is a cached answer rather than an independent choice — Show All
   * Data unhides every one of them and recomputes from the criteria. Reading
   * them as the sheet's own hidden rows kept rows hidden that a new filter
   * wanted to show, and left them hidden after the filter was cleared.
   */
  const hiddenRows = useMemo(() => {
    const set = new Set<number>();
    const filter = layout?.autoFilter ?? null;
    const filtered = filter !== null && Object.keys(filter.applied ?? {}).length > 0;
    const inside = (row: number) =>
      filter !== null && row >= filter.row && row < filter.row + filter.rows;
    for (const row of layout?.hiddenRows ?? []) {
      if (filtered && inside(row)) continue;
      set.add(row);
    }
    for (const [row, hidden] of hiddenOverride.rows) {
      if (hidden) set.add(row);
      else set.delete(row);
    }
    return set;
  }, [layout, hiddenOverride.rows]);

  const hiddenCols = useMemo(() => {
    const set = new Set(layout?.hiddenCols ?? []);
    for (const [col, hidden] of hiddenOverride.cols) {
      if (hidden) set.add(col);
      else set.delete(col);
    }
    return set;
  }, [layout, hiddenOverride.cols]);

  /**
   * The rows the view does not show: the sheet's hidden ones, plus the ones a
   * filter took out. Excel counts a filtered-out row as hidden — its text copy
   * leaves it out, and Alt+; does not keep it — so copy and the selection read
   * this set rather than the sheet's own hidden rows, which deliberately do
   * not include the filter's cached answer.
   */
  const unshownRows = useMemo(() => {
    if (!rowView || !autoFilter) return hiddenRows;
    const set = new Set(hiddenRows);
    for (let row = autoFilter.row + 1; row < autoFilter.row + autoFilter.rows; row += 1) {
      if (!rowView.index.has(row)) set.add(row);
    }
    return set;
  }, [hiddenRows, rowView, autoFilter]);

  /**
   * The sheet's outline groups, rebuilt from the levels the file records, and
   * the header size they ask for: Excel widens the row header by one 24px
   * strip per level (plus one for "outside any group"), and the column header
   * the same way, so the grouping chrome has its own room beside the numbers.
   */
  const outlineData = useMemo(
    () => withSessionOutline(layout?.outline, sessionOutline),
    [layout, sessionOutline],
  );
  const outlineRows = useMemo(
    () => (outlineData ? buildRowOutline(outlineData) : null),
    [outlineData],
  );
  const outlineCols = useMemo(
    () => (outlineData ? buildColOutline(outlineData) : null),
    [outlineData],
  );
  const rowGutter = outlineGutter(outlineRows?.strips ?? 0);
  const colGutter = outlineGutter(outlineCols?.strips ?? 0);

  /**
   * Columns the file hid that the reader has since asked to see. The file keeps
   * no width for them — Excel writes `width="0"` beside the flag — so these
   * come back at the sheet's own default, which is what Excel puts back.
   */
  const revealedCols = useMemo(() => {
    const set = new Set<number>();
    for (const [col, hidden] of hiddenOverride.cols) if (!hidden) set.add(col);
    return set;
  }, [hiddenOverride.cols]);

  /** How many rows the view shows — a filtered view shows fewer. */
  const displayRowCount = rowView ? rowView.rows.length : sheetRowCount;

  /**
   * A display row's place on the sheet.
   *
   * Past the rows this view has, the rest are the blank ones the scroller moves
   * through, numbered on from the sheet's own extent — a filtered view has no
   * room to put them among its own rows, and out there is where they would be
   * hidden anyway. Answering -1 instead left that whole area unpainted.
   */
  const sheetRowOf = useCallback(
    (display: number): number =>
      rowView ? (rowView.rows[display] ?? sheetRowCount + display - displayRowCount) : display,
    [rowView, sheetRowCount, displayRowCount],
  );
  const displayOfRow = useCallback(
    (sheetRow: number): number => (rowView ? (rowView.index.get(sheetRow) ?? -1) : sheetRow),
    [rowView],
  );

  /**
   * What the scroller holds in all: the sheet's own rows and columns, then the
   * blank area. Everything that has to reach the far edge of the scroll — the
   * extent, the hit test — is measured against these rather than the sheet's.
   */
  const rowCount = displayRowCount + voidRows;
  const colCount = sheetColCount + voidCols;

  const cols = useMemo(
    () =>
      buildMetrics(colCount, (index) => {
        // `<col>` describes columns a sheet may hold nothing in, and those runs
        // reach past the last cell; outside the extent the sheet's own default
        // width is the honest answer, not the file's.
        if (index >= sheetColCount) return baseColW;
        if (hiddenCols.has(index)) return 0;
        const own = colOverrides.get(index);
        if (own !== undefined && own > 0) return own;
        // The file's width for a column it hid is the zero beside the flag, so
        // one the reader has brought back takes the sheet's own default.
        return revealedCols.has(index) ? baseColW : (own ?? baseColW);
      }),
    [colCount, sheetColCount, colOverrides, baseColW, hiddenCols, revealedCols],
  );

  const rows = useMemo(
    () =>
      buildMetrics(rowCount, (display) => {
        const row = sheetRowOf(display);
        if (row < 0 || row >= sheetRowCount) return baseRowH;
        if (hiddenRows.has(row)) return 0;
        // What the reader dragged wins over the fit, and the file's own height
        // over a fit that only starts once the row's text has been read.
        return rowOverrides.get(row) ?? autoRowH.get(row) ?? baseRowH;
      }),
    [rowCount, sheetRowCount, rowOverrides, autoRowH, baseRowH, sheetRowOf, hiddenRows],
  );

  return {
    merges,
    displayRows,
    rowView,
    hiddenRows,
    hiddenCols,
    unshownRows,
    outlineRows,
    outlineCols,
    rowGutter,
    colGutter,
    displayRowCount,
    sheetRowOf,
    displayOfRow,
    rowCount,
    colCount,
    cols,
    rows,
  };
}
