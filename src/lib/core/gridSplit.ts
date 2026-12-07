/**
 * The split window's model, shared by the grid and its interaction hooks.
 */

import type { Point, Rect } from "@/lib/core/geometry";

/** The frozen bands in force: the rows pinned above and the columns pinned left. */
export interface Freeze {
  rows: number;
  cols: number;
}

/** Those bands plus the screen room they take, which the paint pass lays cells out in. */
export interface FreezeBands extends Freeze {
  width: number;
  height: number;
}

/**
 * The split's own scroll, held the way Excel draws its bars: one vertical
 * position for the top row of panes and one for the bottom row, and one
 * horizontal position for the left column of panes and one for the right.
 * Two bars per axis is what Excel shows, and it means the panes in one band
 * scroll together.
 */
export interface SplitBands {
  vTop: number;
  vBottom: number;
  hLeft: number;
  hRight: number;
}

/** Which of the four panes a split makes. */
export type PaneId = "tl" | "tr" | "bl" | "br";

/**
 * The grey bar Excel divides a split window with. Measured off its own window:
 * three pixels of `#D3D3D3`, across the whole height and width, header bands
 * included.
 */
export const SPLIT_BAR = 3;

/**
 * The row the split's horizontal bars occupy when the sheet tabs are hidden,
 * at the foot of the grid. With the tabs on screen the bars move up into the
 * tab row itself, where Excel has them, and the sheet gets this row back.
 */
export const SPLIT_BAR_SPACE = 16;

/** One split pane's own scroll, in sheet pixels at 100% zoom. */
export interface PaneOffset {
  top: number;
  left: number;
}

/** One split pane as the paint pass draws it: its own scroll, and the band it owns. */
export interface PaneView {
  id: PaneId;
  /** The pane's own scroll position, in sheet pixels. */
  offset: PaneOffset;
  /** Where its view starts on the canvas, in view units. */
  x: number;
  y: number;
  /** The size of the view handed to the paint pass. */
  width: number;
  height: number;
  /** The part of the canvas the pane owns. */
  clip: Rect;
}

/**
 * The panes a split makes, each a full view of the sheet translated so that
 * its cell area begins at the split. A pane's own header bands are therefore
 * drawn where they belong — the top band for the panes along the top, the
 * number band for those along the left — and clipped away for the others.
 *
 * A zero axis means only the other one is split, which leaves two panes: the
 * native scroller drives the focused one, and the other keeps its offset.
 */
export function splitPanes(
  geometry: Point,
  width: number,
  height: number,
  bands: SplitBands,
  headerW: number,
  headerH: number,
): PaneView[] {
  const hasX = geometry.x > headerW;
  const hasY = geometry.y > headerH;
  /** A pane's scroll is its row band's vertical position and its column band's horizontal one. */
  const paneOffset = (row: "top" | "bottom", col: "left" | "right"): PaneOffset => ({
    top: hasY && row === "bottom" ? bands.vBottom : bands.vTop,
    left: hasX && col === "right" ? bands.hRight : bands.hLeft,
  });
  // A split made at a cell that has since been scrolled out of the window
  // still divides it; the line is pinned to the near edge rather than sent
  // past the far one, which would leave a pane with no pixels to draw into.
  const splitX = Math.max(headerW + 1, Math.min(geometry.x, width - SPLIT_BAR));
  const splitY = Math.max(headerH + 1, Math.min(geometry.y, height - SPLIT_BAR));
  const rightX = splitX + SPLIT_BAR;
  const bottomY = splitY + SPLIT_BAR;

  if (hasX && hasY) {
    const rightW = width - (rightX - headerW);
    const bottomH = height - (bottomY - headerH);
    return [
      {
        id: "tl",
        offset: paneOffset("top", "left"),
        x: 0,
        y: 0,
        width: splitX,
        height: splitY,
        clip: { x: 0, y: 0, w: splitX, h: splitY },
      },
      {
        id: "tr",
        offset: paneOffset("top", "right"),
        x: rightX - headerW,
        y: 0,
        width: rightW,
        height: splitY,
        clip: { x: rightX, y: 0, w: width - rightX, h: splitY },
      },
      {
        id: "bl",
        offset: paneOffset("bottom", "left"),
        x: 0,
        y: bottomY - headerH,
        width: splitX,
        height: bottomH,
        clip: { x: 0, y: bottomY, w: splitX, h: height - bottomY },
      },
      {
        id: "br",
        offset: paneOffset("bottom", "right"),
        x: rightX - headerW,
        y: bottomY - headerH,
        width: rightW,
        height: bottomH,
        clip: { x: rightX, y: bottomY, w: width - rightX, h: height - bottomY },
      },
    ];
  }
  if (hasX) {
    return [
      {
        id: "tl",
        offset: paneOffset("top", "left"),
        x: 0,
        y: 0,
        width: splitX,
        height,
        clip: { x: 0, y: 0, w: splitX, h: height },
      },
      {
        id: "br",
        offset: paneOffset("bottom", "right"),
        x: rightX - headerW,
        y: 0,
        width: width - (rightX - headerW),
        height,
        clip: { x: rightX, y: 0, w: width - rightX, h: height },
      },
    ];
  }
  return [
    {
      id: "tl",
      offset: paneOffset("top", "left"),
      x: 0,
      y: 0,
      width,
      height: geometry.y,
      clip: { x: 0, y: 0, w: width, h: splitY },
    },
    {
      id: "br",
      offset: paneOffset("bottom", "right"),
      x: 0,
      y: bottomY - headerH,
      width,
      height: height - (bottomY - headerH),
      clip: { x: 0, y: bottomY, w: width, h: height - bottomY },
    },
  ];
}
