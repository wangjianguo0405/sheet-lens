import type { MouseEvent as ReactMouseEvent } from "react";

/** How far a press has to travel before it is a drag rather than a click. */
export const DRAG_SLOP = 4;

/**
 * How far past the strip a drag has to be let go before it is a tab torn out
 * of the window rather than a place in the strip. Enough that a reorder can
 * wander off the row a little without opening a window.
 */
export const TEAR_OFF_GAP = 12;

/**
 * Middle-click closes a tab, the gesture every browser puts on one. It listens
 * for `auxclick` rather than `mousedown` so that a left press still selects the
 * tab on release, and it takes the whole tab rather than just its × — the name
 * is the part being aimed at.
 */
export function middleClose(close: () => void) {
  return (event: ReactMouseEvent) => {
    if (event.button !== 1) return;
    close();
  };
}

export interface FileTab {
  path: string;
  fileName: string;
}
