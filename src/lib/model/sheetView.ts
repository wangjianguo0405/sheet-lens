/**
 * Where a sheet's view sits, in sheet-space pixels at 100% zoom, and the
 * session state kept beside it.
 */

import type { Point, ScrollPos } from "@/lib/core/geometry";

/** The rows and columns the reader has hidden or shown this session. */
export interface HiddenOverride {
  rows: Map<number, boolean>;
  cols: Map<number, boolean>;
}

/** Where the view is resting, so a filter can leave it on the same row. */
export interface ViewAnchor {
  /** The sheet the anchor belongs to; a filter on another sheet drops it. */
  id: string;
  /** The sheet row at the top of the scrolling area. */
  row: number;
  /** How far into that row the view was scrolled, in sheet pixels. */
  within: number;
}

export interface SheetView extends ScrollPos {
  top: number;
  left: number;
  /**
   * The filter this sheet was left with, by column. Excel holds one per sheet
   * for as long as the workbook is open, and the column's button goes on
   * showing it, so it belongs here with the scroll position rather than with
   * the rows it happens to hide. Absent means nobody has filtered this sheet
   * yet, which is not the same as having cleared it.
   */
  filters?: Map<number, string[]>;
  /**
   * The zoom the reader left this sheet at, in percent.
   *
   * Excel keeps a zoom per sheet rather than per window: zooming one sheet and
   * switching to another shows that one at its own zoom. Absent means the
   * reader has not zoomed this sheet, so the file's `zoomScale` — or 100% — is
   * where it opens.
   */
  zoom?: number;
  /**
   * Whether the sheet shows its gridlines and its row and column headings.
   *
   * Excel's View > Gridlines and Headings switches, which the Page Layout tab
   * repeats as Sheet Options. Session state like the sizes below: the file
   * says where the sheet opens, and a switch the reader throws belongs to the
   * sheet for as long as the workbook is open — leaving it and coming back
   * finds it as it was left.
   */
  showGrid?: boolean;
  showHeadings?: boolean;
  /**
   * The column widths and row heights the reader has dragged or fitted here.
   *
   * The file's own sizes are only where a sheet starts; what has since been
   * done to it belongs to the sheet for as long as the workbook is open, so
   * leaving one — for another sheet, for another workbook and back — returns it
   * as it was left. Closing the workbook is what puts the file's own back.
   */
  sizes?: { col: Map<number, number>; row: Map<number, number> };
  /**
   * The rows and columns the reader has hidden or shown.
   *
   * The same kind of state as the sizes above, and for the same reason: nothing
   * is written to the workbook, so leaving a sheet — for another one, or for
   * another workbook and back — has to return it as it was left, and closing
   * the workbook is what puts the file's own answer back.
   */
  hidden?: HiddenOverride;
  /**
   * Where shapes have been dragged to, by their index in the sheet's shape
   * list. Session state like the sizes above, and kept here for the same two
   * reasons: leaving the sheet returns it as it was left, and undoing a drag
   * has one place to put the old offsets back.
   */
  shapes?: Map<number, Point>;
}

/** Those positions, by workbook path and then by sheet name. */
export type SheetViews = Map<string, Map<string, SheetView>>;
