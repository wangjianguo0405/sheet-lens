import { useEffect, type RefObject } from "react";

import { sheetIdentity, sheetLayout, type SheetLayout } from "@/lib/data/excel";
import type { Point, ScrollPos } from "@/lib/core/geometry";
import { charsToPx, digitWidthPx, toOverrides } from "@/lib/core/gridMetrics";
import type { HiddenOverride, SheetView, SheetViews } from "@/lib/model/sheetView";
import type { Selection } from "@/lib/model/selection";
import { DEFAULT_ZOOM } from "@/lib/ui/zoom";
import type { SheetSessionSetters } from "@/hooks/grid/gridShared";

/** The sizes the reader themselves set, leaving the file's own out. */
function changedSizes(sizes: Map<number, number>, touched: Set<number>): Map<number, number> {
  const out = new Map<number, number>();
  for (const index of touched) {
    const size = sizes.get(index);
    if (size !== undefined) out.set(index, size);
  }
  return out;
}

export interface UseSheetSessionOptions {
  path: string;
  /** The sheet on screen, by name. */
  sheet: string;
  /** The workbook's read count; a re-read arrives through it. */
  revision: number;
  /** Where each sheet of each workbook was left. */
  views: SheetViews;
  /** The cursor the paint pass has already followed, for the arrival rule. */
  followedRef: RefObject<Selection | null>;
  selectionRef: RefObject<Selection>;
  /** The workbook+sheet whose state is seeded; null until the layout lands. */
  seeded: RefObject<string | null>;
  scrollRef: RefObject<ScrollPos>;
  /** The key shape offsets are filed under for this sheet. */
  shapeMovesKey: string;
  setters: SheetSessionSetters;
  /** The per-sheet state the seeding effect fills in. */
  state: {
    colOverrides: Map<number, number>;
    rowOverrides: Map<number, number>;
    hiddenOverride: HiddenOverride;
    shapeMoves: Map<string, Map<number, Point>>;
  };
  touchedCols: RefObject<Set<number>>;
  touchedRows: RefObject<Set<number>>;
  /** Puts the scroller back where this sheet was left. */
  restoreSheetView: (target: {
    top: number;
    left: number;
    zoom: number;
    view: [number, number] | null;
  }) => void;
  /** Seeds the filters the sheet arrives with. */
  seedSheetFilters: (
    saved: SheetView | undefined,
    layout: SheetLayout,
    alive: () => boolean,
  ) => void;
}

/**
 * The sheet's session: what arrives with it, and what the reader does to it
 * afterwards.
 *
 * A switch fetches the layout, then seeds everything that belongs to that
 * sheet rather than to the window — the file's sizes with the reader's own on
 * top, what was hidden, where the shapes had been dragged, the view and zoom,
 * and the filter. The second effect writes that state back into `views` as it
 * changes, so leaving the sheet and coming back finds it as it was left.
 */
export function useSheetSession({
  path,
  sheet,
  revision,
  views,
  followedRef,
  selectionRef,
  seeded,
  scrollRef,
  shapeMovesKey,
  setters: {
    setLayout,
    setLayoutSheet,
    setBaseColW,
    setBaseRowH,
    setFontFamily,
    setFontSize,
    setShowGrid,
    setShowHeadings,
    setHiddenOverride,
    setColOverrides,
    setRowOverrides,
    setShapeMoves,
    setAutoRowH,
  },
  state: { colOverrides, rowOverrides, hiddenOverride, shapeMoves },
  touchedCols,
  touchedRows,
  restoreSheetView,
  seedSheetFilters,
}: UseSheetSessionOptions) {
  // --- the sheet's layout, once per switch ---
  useEffect(() => {
    // Which workbook and sheet the sizes now in state belong to, so nothing
    // writes them under another sheet's name before this one's layout lands.
    seeded.current = null;
    // The incoming sheet's own cursor is where its view was left, so arriving
    // with it is not a cursor move for the pass below to carry.
    followedRef.current = selectionRef.current;
    let cancelled = false;
    sheetLayout(path, sheet)
      .then((parsed) => {
        if (cancelled) return;
        setLayout(parsed);
        setLayoutSheet(sheetIdentity(path, sheet));
        const colPx = (chars: number) =>
          charsToPx(chars, digitWidthPx(parsed.fontFamily, parsed.fontSizePx));
        setBaseColW(colPx(parsed.defaultColWidthChars));
        setBaseRowH(parsed.defaultRowHeightPx);
        setFontFamily(parsed.fontFamily);
        setFontSize(parsed.fontSizePx);
        // What the reader has dragged or fitted since wins over the file's own
        // sizes, which are only where this sheet started. Same for what they
        // hid and for the display switches: the sheet comes back as it was
        // left, not as the file has it.
        const saved = views.get(path)?.get(sheet);
        setShowGrid(saved?.showGrid ?? parsed.showGridLines);
        // A layout dumped before the field existed reads as the default, on.
        setShowHeadings(saved?.showHeadings ?? parsed.showHeadings ?? true);
        seeded.current = sheetIdentity(path, sheet);
        setHiddenOverride(saved?.hidden ?? { rows: new Map(), cols: new Map() });
        // The file's own sizes, with the ones the reader changed on top. The
        // saved maps hold only their changes, so a workbook read again brings
        // every row and column it re-sized with it instead of keeping the
        // previous file's heights pinned over the new ones.
        const cols = toOverrides(parsed.colWidthsChars, colPx);
        const rows = toOverrides(parsed.rowHeightsPx);
        const savedCols = saved?.sizes?.col;
        const savedRows = saved?.sizes?.row;
        touchedCols.current = new Set(savedCols?.keys() ?? []);
        touchedRows.current = new Set(savedRows?.keys() ?? []);
        setColOverrides(savedCols ? new Map([...cols, ...savedCols]) : cols);
        setRowOverrides(savedRows ? new Map([...rows, ...savedRows]) : rows);
        setShapeMoves((current) =>
          new Map(current).set(shapeMovesKey, saved?.shapes ?? new Map<number, Point>()),
        );
        // The rows the file left without a height are fitted again from this
        // sheet's own text, so the previous sheet's heights never linger.
        setAutoRowH(new Map());

        // Put back the view this sheet was left at, before anything is
        // fetched, so the first paint is the right block rather than A1's.
        // Excel keeps a window position per sheet and restores it on the way
        // in, even where that leaves the active cell off screen. The zoom is
        // the sheet's own too: what the reader left it at, then the file's
        // `zoomScale`, then 100%.
        restoreSheetView({
          top: saved?.top ?? 0,
          left: saved?.left ?? 0,
          zoom: saved?.zoom ?? parsed.zoomScale ?? DEFAULT_ZOOM,
          view: saved ? null : (parsed.viewTopLeft ?? null),
        });

        seedSheetFilters(saved, parsed, () => !cancelled);
      })
      .catch(() => {
        // .xls and .ods have no zip layout to read; the fallbacks stand.
      });
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps -- restoreSheetView/seedSheetFilters are stable
  }, [path, sheet, revision, views]);

  /**
   * Keeps what the reader has dragged or fitted on the sheet it was done to.
   *
   * Held back until the layout for *this* workbook and sheet has arrived: a
   * switch — another sheet, or another workbook whose sheet happens to share
   * this one's name — leaves the previous sizes in state for a render, and
   * writing those under the new sheet's name would hand it the wrong ones.
   */
  useEffect(() => {
    if (seeded.current !== sheetIdentity(path, sheet)) return;
    const bySheet = views.get(path) ?? new Map<string, SheetView>();
    const view = bySheet.get(sheet) ?? { ...scrollRef.current };
    bySheet.set(sheet, {
      ...view,
      // Only the sizes the reader set. The rest of the overrides are the
      // file's own, and a workbook read again may have changed them.
      sizes: {
        col: changedSizes(colOverrides, touchedCols.current),
        row: changedSizes(rowOverrides, touchedRows.current),
      },
      hidden: hiddenOverride,
      shapes: shapeMoves.get(shapeMovesKey) ?? new Map(),
    });
    views.set(path, bySheet);
  }, [
    views,
    path,
    sheet,
    colOverrides,
    rowOverrides,
    hiddenOverride,
    shapeMoves,
    shapeMovesKey,
    seeded,
    scrollRef,
    touchedCols,
    touchedRows,
  ]);
}
