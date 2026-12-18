import { cellRef } from "@/lib/core/column";
import type { Extent, Metrics } from "@/lib/core/gridMetrics";
import { spanAt, digitWidthPx } from "@/lib/core/gridMetrics";
import type { BorderEdge, MergeRect, SheetLayout } from "@/lib/data/excel";
import type { CellRect } from "@/lib/core/geometry";
import type { Selection } from "@/lib/model/selection";
import { selectionAnchor } from "@/lib/model/selection";
import type { SheetLookups, SheetRef } from "@/hooks/grid/gridShared";
import type { ShapeDebugFacts } from "@/components/grid/ShapeDebug";

/** Everything the readout for one frame is built from. */
export interface DebugFactsInput {
  /** Whether the readout is switched on; a packaged build never reports. */
  on: boolean;
  selection: Selection;
  displayOfRow: (row: number) => number;
  lookups: Pick<SheetLookups, "styleAt" | "cellAt">;
  sheetRef: Pick<SheetRef, "sheet">;
  sheetExtent: Pick<Extent, "rows" | "cols">;
  merges: MergeRect[];
  cols: Metrics;
  rows: Metrics;
  outsidePrint: (row: number, col: number) => boolean;
  fontSize: number;
  fontFamily: string | null;
  layout: SheetLayout | null;
  baseColW: number;
  baseRowH: number;
  showGrid: boolean;
  colWidths: Map<number, number>;
  printArea: CellRect | null;
  /** The paint timings, already described for the readout. */
  timings: string;
}

/**
 * What the hidden readout says about the sheet and the cell under the cursor.
 *
 * Gathered here rather than in the grid because this is where the layout is
 * known: `styleAt` applies the same cell → row → column rule the drawing does,
 * so what is printed is what is on screen. `debugPanels.ts` says how it is
 * switched on.
 */
export function debugFactsOf(input: DebugFactsInput): ShapeDebugFacts | null {
  if (!input.on) return null;
  const {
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
    timings,
  } = input;

  const { row, col } = selectionAnchor(selection);
  const display = displayOfRow(row);
  const style = styleAt(row, col);
  const value = cellAt(row, col);
  const edge = (found: BorderEdge | null | undefined) =>
    found ? `${found.line} ${found.width}px ${found.color ?? "auto"} r${found.rank}` : "none";
  const merge = merges.find(
    (m) => row >= m.row && row < m.row + m.rows && col >= m.col && col < m.col + m.cols,
  );
  const cellReadout = [
    `${cellRef(row, col)}   ${spanAt(cols.offsets, col)}×${spanAt(rows.offsets, display)} @ (${cols.offsets[col] ?? "?"}, ${rows.offsets[display] ?? "?"})`,
    `  value: ${value ? `${value.kind} ${JSON.stringify(value.text)}` : "not loaded"}`,
    style
      ? `  style: font ${style.family ?? "(workbook)"} ${style.sizePx ?? fontSize}px${style.bold ? " bold" : ""}  colour ${style.color ?? "auto"}  fill ${style.fill ?? "none"}  align ${style.horizontal ?? "auto"}/${style.vertical ?? "bottom"}  indent ${style.indent}  wrap ${style.wrap ? "yes" : "no"}`
      : "  style: none",
    `  borders: top ${edge(style?.border?.top)}  right ${edge(style?.border?.right)}  bottom ${edge(style?.border?.bottom)}  left ${edge(style?.border?.left)}`,
    `  merge: ${merge ? `r${merge.row} c${merge.col} ${merge.rows}×${merge.cols}` : "no"}   outside print area: ${outsidePrint(row, col) ? "yes" : "no"}`,
  ].join("\n");

  return {
    sheet,
    rows: sheetRows,
    cols: sheetCols,
    fontFamily,
    fontSizePx: fontSize,
    digitWidth: digitWidthPx(fontFamily, fontSize),
    defaultColChars: layout?.defaultColWidthChars ?? null,
    defaultColPx: baseColW,
    defaultRowPx: baseRowH,
    showGrid,
    merges: merges.length,
    colWidths,
    printArea,
    cellReadout,
    timings,
  };
}
