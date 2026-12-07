/**
 * The plain shapes the grid measures in: a point and a rectangle.
 *
 * The same shape can carry different coordinate spaces — sheet pixels, CSS
 * pixels, a canvas's own units — so a function taking one says which space it
 * means, and callers do not trade values between spaces just because the type
 * matches.
 */

/** A point in the grid's screen space. */
export type Point = { x: number; y: number };

/** A rectangle in the grid's screen space. */
export interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** A width and a height, in the grid's screen space. */
export interface Size {
  width: number;
  height: number;
}

/** A block of cells on the sheet: its top-left cell and its size. */
export interface CellRect {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

/** A scroll position, in sheet-space pixels at 100% zoom. */
export interface ScrollPos {
  top: number;
  left: number;
}
