/**
 * The groups of values the grid's hooks share.
 *
 * A hook takes the group it reads from rather than the same six numbers every
 * other hook also takes; each group is built once in CanvasGrid and handed to
 * every hook that reads it. These are plain objects, not a context: what a hook
 * depends on stays visible at its call site.
 */

import type { Dispatch, RefObject, SetStateAction } from "react";

import type { Cell, CellPos, CellStyle, MergeRect, SheetLayout, SheetRef } from "@/lib/data/excel";
import type { Point } from "@/lib/core/geometry";
import type { PaneId, SplitBands } from "@/lib/core/gridSplit";
import type { GridView } from "@/lib/render/gridView";
import type { Area, Selection } from "@/lib/model/selection";
import type { HiddenOverride } from "@/lib/model/sheetView";

/** The scroller and the zoom every interaction hook reads its client box through. */
export interface ViewportRefs {
  viewportRef: RefObject<HTMLDivElement | null>;
  zoomRef: RefObject<number>;
}

export type { SheetRef };

/** The rows and columns hidden on the sheet, for hit walking and drag reveal/hide. */
export interface HiddenLines {
  rows: ReadonlySet<number>;
  cols: ReadonlySet<number>;
}

/** The sheet's geometry as of the last render. */
export interface GridMetrics {
  headerW: number;
  headerH: number;
  cols: GridView["cols"];
  rows: GridView["rows"];
  /** How many display rows the view has — sheet rows a filter has not taken out. */
  displayRowCount: number;
  /** The display row a sheet row is drawn at, or -1 when it is not drawn. */
  displayOfRow: (row: number) => number;
  /** The sheet row a display row shows. */
  sheetRowOf: (display: number) => number;
}

/** The cell lookups, shared by every hook that reads cells rather than draws them. */
export interface SheetLookups {
  cellAt: (row: number, col: number) => Cell | null;
  styleAt: (row: number, col: number) => CellStyle | null;
  mergeAt: (row: number, col: number) => MergeRect | null;
}

/** What a selection press may do, shared by the key and pointer hooks. */
export interface SelectCommands {
  onSelect: (selection: Selection) => void;
  select: (row: number, col: number) => void;
  rangeWithMerges: (from: CellPos, to: CellPos) => Area;
}

/** The DOM refs the paint pass draws into or measures. */
export interface GridPaintRefs {
  baseRef: RefObject<HTMLCanvasElement | null>;
  overlayRef: RefObject<HTMLCanvasElement | null>;
  overlayAreaRef: RefObject<HTMLDivElement | null>;
  promptRef: RefObject<HTMLDivElement | null>;
  promptInfoRef: RefObject<CellPos | null>;
  filterSlots: RefObject<Map<number, HTMLDivElement>>;
  editorRef: RefObject<HTMLDivElement | null>;
  editingRef: RefObject<CellPos | null>;
  pageLayerRef: RefObject<HTMLDivElement | null>;
  shapesInnerRef: RefObject<HTMLDivElement | null>;
  paneLayers: RefObject<Map<PaneId, HTMLDivElement>>;
  paneInners: RefObject<Map<PaneId, HTMLDivElement>>;
  markRef: RefObject<HTMLDivElement | null>;
}

/** The split window's lines and the reader's own split, when there is one. */
export interface SplitState {
  splitGeometry: Point | null;
  splitBands: SplitBands | null;
  setSplitBands: Dispatch<SetStateAction<SplitBands | null>>;
}

/** The per-sheet state `useSheetSession` seeds when a sheet arrives. */
export interface SheetSessionSetters {
  setLayout: Dispatch<SetStateAction<SheetLayout | null>>;
  setLayoutSheet: Dispatch<SetStateAction<string | null>>;
  setBaseColW: Dispatch<SetStateAction<number>>;
  setBaseRowH: Dispatch<SetStateAction<number>>;
  setFontFamily: Dispatch<SetStateAction<string | null>>;
  setFontSize: Dispatch<SetStateAction<number>>;
  /** Reports the display the sheet opens with; the app holds the switch. */
  setShowGrid: (on: boolean) => void;
  setShowHeadings: (on: boolean) => void;
  setHiddenOverride: Dispatch<SetStateAction<HiddenOverride>>;
  setColOverrides: Dispatch<SetStateAction<Map<number, number>>>;
  setRowOverrides: Dispatch<SetStateAction<Map<number, number>>>;
  setShapeMoves: Dispatch<SetStateAction<Map<string, Map<number, Point>>>>;
  setAutoRowH: Dispatch<SetStateAction<Map<number, number>>>;
}
