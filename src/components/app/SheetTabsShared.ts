import type { UnhideAnchor } from "@/components/dialogs/UnhideDialog";

/** How far a press has to travel before it is a drag rather than a click. */
export const DRAG_SLOP = 4;

/** A tab being dragged: where it started, where the pointer is, and the gap it is over. */
export interface TabDrag {
  name: string;
  from: number;
  x: number;
  last: number;
  moved: boolean;
  gap: number | null;
}

/**
 * Where a menu stands, as the point a dialog replacing it hangs from: its left
 * edge, and its foot measured up from the window's own foot — the two the
 * dialog's fixed positioning wants.
 */
export function anchorOf(node: HTMLElement | null): UnhideAnchor | null {
  if (!node) return null;
  const box = node.getBoundingClientRect();
  return { left: box.left, bottom: window.innerHeight - box.bottom };
}

/**
 * Excel's sheet name, in whichever of black and white survives the tab's colour —
 * which is what Excel does, and what decides whether a light green tab takes
 * black type or a blue one takes white. The weights are the usual
 * luma ones, so a colour lands on the side its brightness says.
 */
export function readableOn(color: string): string {
  const channel = (at: number) => parseInt(color.slice(at, at + 2), 16);
  const luma = 0.299 * channel(1) + 0.587 * channel(3) + 0.114 * channel(5);
  return luma > 128 ? "#000000" : "#ffffff";
}

/**
 * The active tab is drawn the way Windows draws a folder tab rather than filled
 * like the rest: a pale wash of the sheet's colour, brightest at the top, with
 * Excel's green rule under the name. A sheet with no colour of its own gets the
 * same shape in plain white, which is what makes an uncoloured strip readable.
 */
export function activeWash(color: string): string {
  return `linear-gradient(180deg, color-mix(in srgb, ${color} 2%, #fff), color-mix(in srgb, ${color} 45%, #fff))`;
}
