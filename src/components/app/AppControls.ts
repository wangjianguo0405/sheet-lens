import type { ViewMode } from "@/lib/core/viewMode";
import type { ActiveCellStyle, CellFormat } from "@/lib/model/formats";

/** The reader's style controls, shared by the ribbon and its child tabs. */
export interface StyleControls {
  activeStyle: ActiveCellStyle | null;
  /** Lays a font or alignment choice over the selection; null takes it off. */
  onFormat: (patch: CellFormat | null) => void;
  /** What the bucket fills with when it is pressed rather than its caret. */
  markColor: string;
  /** Shades the selection, or lifts the shading off it when `fill` is null. */
  onMark: (fill: string | null) => void;
  /** What the font-colour button paints text with, likewise. */
  fontColor: string;
  /** Null is "Automatic": the reader's colour comes off the cell. */
  onFontColor: (color: string | null) => void;
}

/** The style controls plus the font families the viewer can offer. */
export interface FontControls extends StyleControls {
  fonts: string[];
}

/** The undo history's readout and its two commands. */
export interface UndoControls {
  /** The session's own edits, taken back and put again; greyed when empty. */
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
}

/** The workbook's panel and display switches, each with its toggle. */
export interface ViewSwitches {
  /**
   * Whether the sheet on screen shows Excel's gridlines and row/column
   * headings. View > Show and Page Layout > Sheet Options are the same two
   * switches, so both groups read and flip these.
   */
  showGrid: boolean;
  onToggleGridLines: () => void;
  showHeadings: boolean;
  onToggleHeadings: () => void;
  /** Whether the cursor's row and column are washed, and the switch for it. */
  focusCell: boolean;
  onToggleFocusCell: () => void;
  sidebarOpen: boolean;
  onToggleSidebar: () => void;
  sheetTabsOpen: boolean;
  onToggleSheetTabs: () => void;
}

/** Which of Excel's views the sheet is drawn in, and the zoom. */
export interface ViewZoomControls {
  view: ViewMode;
  onView: (view: ViewMode) => void;
  /** The grid's zoom, in percent. */
  zoom: number;
  onZoom: (zoom: number) => void;
}
