import { useCallback, useEffect, type Dispatch, type RefObject, type SetStateAction } from "react";

import {
  filteredRows,
  type AutoFilter,
  type FilterCriterion,
  type SheetLayout,
} from "@/lib/data/excel";
import type { FilterCount, FilterPane } from "@/lib/model/formats";
import { toFilters } from "@/lib/core/gridMetrics";
import type { ScrollPos } from "@/lib/core/geometry";
import type { SheetView, SheetViews, ViewAnchor } from "@/lib/model/sheetView";
import type { SheetRef } from "@/hooks/grid/gridShared";

async function computeVisibleRows(
  sheetRef: SheetRef,
  filter: AutoFilter | null,
  filters: Map<number, string[]>,
): Promise<number[] | null> {
  if (!filter || filters.size === 0) return null;
  const criteria: FilterCriterion[] = [...filters].map(([col, values]) => ({
    col,
    values,
  }));
  return filteredRows(sheetRef, {
    firstRow: filter.row + 1,
    lastRow: filter.row + filter.rows - 1,
    criteria,
  });
}

export interface UseGridFiltersOptions {
  sheetRef: SheetRef;
  views: SheetViews;
  /** Where a filter was left is filed beside the sheet's position. */
  scrollRef: RefObject<ScrollPos>;
  /** The filter in force, as the ribbon and the file decided it. */
  autoFilter: AutoFilter | null;
  /** The ribbon's own decision for this sheet, when it has one. */
  filterPane?: FilterPane | null;
  /** The status bar's count of rows the filter hides. */
  onFiltered?: (filtered: FilterCount | null) => void;
  /** The row the view is on now, so a filter leaves it there. */
  captureAnchor: () => ViewAnchor | null;
  pendingAnchor: RefObject<ViewAnchor | null>;
  visibleRows: number[] | null;
  setFilters: Dispatch<SetStateAction<Map<number, string[]>>>;
  setVisibleRows: Dispatch<SetStateAction<number[] | null>>;
}

/**
 * Applying a filter and filing it with the sheet: which rows it leaves, the
 * count the status bar shows, and the decision a sheet arrives with — the
 * reader's own filter, then the file's `<autoFilter>`, unless the ribbon has
 * overruled both.
 *
 * This is a viewer, so a filter is session state: it is kept in `views` beside
 * the scroll position, never written back, and a sheet re-read from disk starts
 * from what the file says again.
 */
export function useGridFilters({
  sheetRef,
  views,
  scrollRef,
  autoFilter,
  filterPane,
  onFiltered,
  captureAnchor,
  pendingAnchor,
  visibleRows,
  setFilters,
  setVisibleRows,
}: UseGridFiltersOptions) {
  const { path, sheet } = sheetRef;
  /**
   * Files the filter away beside the sheet's scroll position. Without this the
   * sheet's layout is fetched again on the way back in and the filter is seeded
   * from the workbook's own `<autoFilter>` — which knows nothing about a
   * filter applied here, since this is a viewer and never writes one back.
   */
  const rememberFilters = useCallback(
    (next: Map<number, string[]>) => {
      const bySheet = views.get(path) ?? new Map<string, SheetView>();
      const view = bySheet.get(sheet) ?? { ...scrollRef.current };
      bySheet.set(sheet, { ...view, filters: next });
      views.set(path, bySheet);
    },
    [views, path, sheet, scrollRef],
  );

  const applyFilters = useCallback(
    async (next: Map<number, string[]>, target: AutoFilter | null) => {
      // The row the view is on now, so the filter leaves it there rather than
      // at a pixel the rows are about to move out from under.
      pendingAnchor.current = captureAnchor();
      setFilters(next);
      rememberFilters(next);
      try {
        setVisibleRows(await computeVisibleRows(sheetRef, target, next));
      } catch {
        setVisibleRows(null);
      }
    },
    [sheetRef, rememberFilters, captureAnchor, pendingAnchor, setFilters, setVisibleRows],
  );

  /**
   * The sheet's filter as it arrives: what this session left it holding beats
   * what the workbook stores — an empty map is a filter the reader cleared,
   * not one that was never set. The ribbon's decision comes first: an area it
   * added starts with no criteria, and clearing the file's takes them all away.
   */
  const seedSheetFilters = useCallback(
    (saved: SheetView | undefined, layout: SheetLayout, alive: () => boolean) => {
      const next =
        filterPane?.off || filterPane?.area
          ? new Map<number, string[]>()
          : (saved?.filters ?? toFilters(layout.autoFilter?.applied));
      if (next.size > 0) {
        setFilters(next);
        computeVisibleRows(sheetRef, layout.autoFilter, next)
          .then((found) => {
            if (alive()) setVisibleRows(found);
          })
          .catch(() => {});
      } else {
        setFilters(new Map());
        setVisibleRows(null);
      }
    },
    [filterPane, sheetRef, setFilters, setVisibleRows],
  );

  /**
   * The ribbon's filter decision changes where the filter is, so nothing it
   * held before survives: an added area starts unfiltered, and clearing the
   * file's filter takes its criteria with it. The layout fetch seeds a fresh
   * sheet; this is the same rule for a sheet already on screen.
   */
  useEffect(() => {
    if (!filterPane) return;
    setFilters(new Map());
    setVisibleRows(null);
  }, [filterPane, setFilters, setVisibleRows]);

  /**
   * The status bar is told how many rows the filter is hiding, which is where
   * Excel says it. It used to be a band wedged above the grid, which cost a row
   * of the sheet to say something the sheet is already showing.
   */
  useEffect(() => {
    onFiltered?.(
      visibleRows && autoFilter ? { shown: visibleRows.length, total: autoFilter.rows - 1 } : null,
    );
  }, [visibleRows, autoFilter, onFiltered]);

  return { applyFilters, seedSheetFilters };
}
