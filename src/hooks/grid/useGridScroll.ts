import { useCallback, useEffect, useLayoutEffect, useRef, type RefObject } from "react";

import type { PaintLayers } from "@/lib/render/gridView";
import { sheetIdentity } from "@/lib/data/excel";
import type { ScrollPos, Size } from "@/lib/core/geometry";
import type { SheetView, SheetViews } from "@/lib/model/sheetView";
import { MAX_ZOOM, MIN_ZOOM } from "@/lib/ui/zoom";
import type { GridMetrics, SheetRef, ViewportRefs } from "@/hooks/grid/gridShared";

export interface UseGridScrollOptions {
  viewport: ViewportRefs;
  /** The sheet-space position the paint reads. Owned by the grid. */
  scrollRef: RefObject<ScrollPos>;
  /** Where each sheet of each workbook was left scrolled. */
  views: SheetViews;
  sheetRef: SheetRef;
  zoom: number;
  /** The zoom the reader asked for. */
  onZoom: (percent: number) => void;
  /** Paints the grid now, for the effects that move the scroller under it. */
  paintRef: RefObject<(layers: PaintLayers) => void>;
  schedule: (layers: PaintLayers) => void;
  refreshRowHeader: () => void;
  resizeVoid: RefObject<() => void>;
  /** The workbook+sheet whose sizes are in state; null until they are seeded. */
  seeded: RefObject<string | null>;
  metrics: GridMetrics;
  /** The frozen band, which the file's own view is measured past. */
  freeze: Size;
}

/** Where a sheet's view should be put back, when it arrives. */
export interface SheetViewTarget {
  top: number;
  left: number;
  /** The zoom to open at, before clamping. */
  zoom: number;
  /** The file's own `viewTopLeft`, waiting for the metrics; null when it has a saved view. */
  view: [number, number] | null;
}

/**
 * The scroller's position: restoring where a sheet was left, keeping that
 * position beside the sheet in `views`, the zoom each sheet carries, and the
 * repaint a scroll asks for.
 *
 * A scroll is a ref write, not a render — the scroll offset is what the paint
 * pass reads — so this hook never mirrors the position into state.
 */
export function useGridScroll({
  viewport: { viewportRef, zoomRef },
  scrollRef,
  views,
  sheetRef: { path, sheet },
  zoom,
  onZoom,
  paintRef,
  schedule,
  refreshRowHeader,
  resizeVoid,
  seeded,
  metrics: { cols, rows, displayOfRow },
  freeze,
}: UseGridScrollOptions) {
  /**
   * The cell the file's own view starts at, waiting for the metrics that turn
   * it into a scroll offset. A sheet with no view of its own in this session
   * opens where Excel left it, not at A1.
   */
  const pendingView = useRef<[number, number] | null>(null);
  /**
   * Set while a sheet's own zoom is being put back, so the effect that keeps
   * the reader's zoom does not record it as one of theirs.
   */
  const restoringZoom = useRef(false);

  /** Moves the scroller to a sheet-space offset, through the paint refs. */
  const setScrollTo = useCallback(
    (top: number, left: number) => {
      scrollRef.current = { top, left };
      const el = viewportRef.current;
      const z = zoomRef.current;
      if (el) {
        el.scrollTop = top * z;
        el.scrollLeft = left * z;
      }
    },
    [viewportRef, zoomRef, scrollRef],
  );

  /**
   * Puts a sheet back where it was left: the view this session remembers, the
   * zoom the reader left it at (the file's `zoomScale`, then 100%), and the
   * file's own view for a sheet nobody has scrolled yet.
   */
  const restoreSheetView = useCallback(
    (target: SheetViewTarget) => {
      setScrollTo(target.top, target.left);
      const wanted = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, target.zoom));
      if (wanted !== zoomRef.current * 100) {
        restoringZoom.current = true;
        onZoom(wanted);
      }
      pendingView.current = target.view;
    },
    [setScrollTo, onZoom, zoomRef],
  );

  const handleScroll = useCallback(() => {
    const node = viewportRef.current;
    if (!node) return;
    const z = zoomRef.current;
    const bySheet = views.get(path) ?? new Map<string, SheetView>();
    // Spreads whatever the sheet already holds, so scrolling does not drop the
    // filter filed beside the position.
    const view = {
      ...bySheet.get(sheet),
      top: node.scrollTop / z,
      left: node.scrollLeft / z,
    };
    scrollRef.current = view;
    bySheet.set(sheet, view);
    views.set(path, bySheet);
    refreshRowHeader();
    // The blank area is what makes a scroll past the data possible at all, so
    // every scroll asks for as much of it as the next one will want.
    resizeVoid.current();
    schedule("both");
  }, [refreshRowHeader, schedule, views, path, sheet, viewportRef, zoomRef, scrollRef, resizeVoid]);

  /**
   * The zoom the reader chose, kept for this sheet the way Excel keeps one per
   * sheet — leaving a sheet for another, or for another workbook and back,
   * returns it at the zoom it was left at. A zoom that arrives with the sheet
   * is not a choice of theirs and is not recorded: it was put back above.
   */
  useEffect(() => {
    if (restoringZoom.current) {
      restoringZoom.current = false;
      return;
    }
    if (seeded.current !== sheetIdentity(path, sheet)) return;
    const bySheet = views.get(path) ?? new Map<string, SheetView>();
    const view = bySheet.get(sheet) ?? { ...scrollRef.current };
    bySheet.set(sheet, { ...view, zoom });
    views.set(path, bySheet);
    // Keyed on the zoom alone on purpose: moving to another sheet must not
    // record the zoom it opens at under the new sheet's name — the seed above
    // already did that, and re-running here would overwrite what was left.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [zoom]);

  /**
   * Puts the scroller back on the position it believes it holds.
   *
   * The blank area is grown from what the view wants, so it arrives a render
   * after the sheet does — and a sheet restored to a view deep in the blank
   * area can find its position clamped before that area exists, leaving the
   * scroller at one offset and the paint at another. Growing the area fixes the
   * reach; this puts the position back on it.
   *
   * A scroll the user made sets both to the same thing, so this only ever moves
   * the clamped case.
   */
  useLayoutEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const z = zoomRef.current;
    const { top, left } = scrollRef.current;
    if (Math.abs(el.scrollTop - top * z) > 0.5) el.scrollTop = top * z;
    if (Math.abs(el.scrollLeft - left * z) > 0.5) el.scrollLeft = left * z;
  }, [cols, rows, viewportRef, zoomRef, scrollRef]);

  // A zoom change resizes the spacer, so the scroller has to be put back on the
  // same sheet coordinates or the view jumps.
  useLayoutEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    el.scrollTop = scrollRef.current.top * zoomRef.current;
    el.scrollLeft = scrollRef.current.left * zoomRef.current;
    paintRef.current("both");
    resizeVoid.current();
  }, [zoom, viewportRef, zoomRef, scrollRef, paintRef, resizeVoid]);

  /**
   * The file's own view, applied once the row and column sizes it is measured
   * against exist. It runs after the zoom effect above, which would otherwise
   * put the scroll back where the old zoom left it.
   */
  useEffect(() => {
    const target = pendingView.current;
    if (!target) return;
    pendingView.current = null;
    const display = displayOfRow(target[0]);
    // A frozen band is drawn on top of the scrolling area, so the row the file
    // names is already visible at scroll zero once it sits just below the band.
    // Excel's `ScrollRow` is that cell, not an absolute offset — subtracting the
    // band is what puts the pane's first cell where the file left it.
    const top = Math.max(0, (display >= 0 ? rows.offsets[display] : 0) - freeze.height);
    const left = Math.max(0, (cols.offsets[target[1]] ?? 0) - freeze.width);
    setScrollTo(top, left);
  }, [cols, rows, displayOfRow, freeze, setScrollTo]);

  return { handleScroll, restoreSheetView };
}
