import { useEffect, useMemo, useRef, useState, useSyncExternalStore } from "react";

import { debugFactsOf } from "@/components/grid/GridDebugFacts";
import type { PaintReadout } from "@/hooks/grid/useGridPaint";
import type { CellRect } from "@/lib/core/geometry";
import type { Extent, Metrics } from "@/lib/core/gridMetrics";
import type { MergeRect, SheetLayout } from "@/lib/data/excel";
import type { Selection } from "@/lib/model/selection";
import { describePaint, type PaintTimings } from "@/lib/render/paintTimings";
import { shapeDebugEnabled, subscribeShapeDebug } from "@/lib/ui/debugPanels";
import type { SheetLookups, SheetRef } from "@/hooks/grid/gridShared";

interface GridDebugReadoutOptions {
  /** Tells the sheet apart, so the paint counters start over on a switch. */
  sheetRef: SheetRef;
  selection: Selection;
  displayOfRow: (row: number) => number;
  lookups: Pick<SheetLookups, "styleAt" | "cellAt">;
  merges: MergeRect[];
  cols: Metrics;
  rows: Metrics;
  outsidePrint: (row: number, col: number) => boolean;
  fontSize: number;
  fontFamily: string | null;
  sheetExtent: Extent;
  layout: SheetLayout | null;
  baseColW: number;
  baseRowH: number;
  showGrid: boolean;
  colWidths: Map<number, number>;
  printArea: CellRect | null;
}

/**
 * The hidden readout's paint counters and the facts it prints, for the panel
 * `debugPanels.ts` toggles (Ctrl+Shift+D).
 *
 * The facts are gathered here because this is where the layout is known:
 * `styleAt` applies the same cell → row → column rule the drawing does, so
 * what is printed is what is on screen.
 */
export function useGridDebugReadout({
  sheetRef: { key: sheetKey, sheet },
  selection,
  displayOfRow,
  lookups: { styleAt, cellAt },
  merges,
  cols,
  rows,
  outsidePrint,
  fontSize,
  fontFamily,
  sheetExtent: { rows: sheetRows, cols: sheetCols },
  layout,
  baseColW,
  baseRowH,
  showGrid,
  colWidths,
  printArea,
}: GridDebugReadoutOptions) {
  /**
   * How long the last frame took, per layer, for the hidden readout. A
   * synthetic sheet cannot reproduce what a real design document costs, so
   * these numbers have to come from the app itself.
   */
  const perf = useRef<PaintTimings>({
    overlayMs: 0,
    layers: 0,
    stats: null,
    base: [],
    surface: [],
    text: [],
    cells: [],
  });

  // A window holding two sheets would describe neither, so a switch starts over
  // and the readout says so until the first pass lands.
  useEffect(() => {
    perf.current.base.length = 0;
    perf.current.surface.length = 0;
    perf.current.text.length = 0;
    perf.current.cells.length = 0;
  }, [sheetKey]);

  /**
   * Bumped to make the readout recompute, so it tracks a scroll instead of
   * waiting for the next selection change. The ref mirrors `readoutOn` because
   * the paint pass reads it outside React's render.
   */
  const [readoutTick, setReadoutTick] = useState(0);
  const lastReadoutTick = useRef(0);
  const readoutOnRef = useRef(false);

  const paintReadout = useMemo<PaintReadout>(
    () => ({ perf, readoutOnRef, lastReadoutTick, setReadoutTick }),
    [perf, readoutOnRef, lastReadoutTick, setReadoutTick],
  );

  /** Whether the hidden readout is on; Ctrl+Shift+D flips it. */
  const readoutOn = useSyncExternalStore(subscribeShapeDebug, shapeDebugEnabled);
  readoutOnRef.current = readoutOn;

  /**
   * What the hidden readout prints, for the panel `debugPanels.ts` toggles.
   *
   * `import.meta.env.DEV` first, so a packaged build drops the whole block, and
   * the toggle second, so it is not built on every selection change while
   * nobody is looking at it.
   */
  const debugFacts = useMemo(() => {
    if (!import.meta.env.DEV || !readoutOn) return null;
    // Read so the memo recomputes when the paint counters move: they live in
    // a ref, which on its own is invisible to this dependency list.
    void readoutTick;
    return debugFactsOf({
      on: readoutOn,
      selection,
      displayOfRow,
      lookups: { styleAt, cellAt },
      sheetRef: { sheet },
      sheetExtent: { rows: sheetRows, cols: sheetCols },
      merges,
      cols,
      rows,
      outsidePrint,
      fontSize,
      fontFamily,
      layout,
      baseColW,
      baseRowH,
      showGrid,
      colWidths,
      printArea,
      timings: describePaint(perf.current),
    });
  }, [
    readoutOn,
    readoutTick,
    selection,
    displayOfRow,
    styleAt,
    cellAt,
    merges,
    cols,
    rows,
    outsidePrint,
    fontSize,
    fontFamily,
    sheet,
    sheetRows,
    sheetCols,
    layout,
    baseColW,
    baseRowH,
    showGrid,
    colWidths,
    printArea,
  ]);

  return { paintReadout, debugFacts };
}
