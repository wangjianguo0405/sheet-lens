import type { RefObject } from "react";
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

/** The sheet strip's commands, shared by the strip, its tabs and its menus. */
export interface SheetActions {
  onSelect: (name: string) => void;
  /**
   * A click on a tab, with the modifiers that make it a group: Ctrl adds or
   * removes one sheet, Shift takes the run from the anchor to this one.
   */
  onTabClick: (name: string, mods: { ctrl: boolean; shift: boolean }) => void;
  /** Sets one sheet's tab colour, or takes the reader's off it when null. */
  onColor: (sheet: string, color: string | null) => void;
  /** Takes a sheet off the strip, for as long as the workbook is open. */
  onHide: (sheet: string) => void;
  /**
   * Opens the dialog that offers the hidden sheets back, told where this menu
   * stood so the dialog can take its place.
   */
  onUnhide: (at: UnhideAnchor | null) => void;
  /**
   * A tab dragged to another place in the strip: both are indices into
   * `sheets`, which is what is on the strip and not the workbook's own list —
   * the hidden sheets are not there to be dragged past.
   */
  onReorder: (from: number, to: number) => void;
}

/** The state one sheet tab is drawn from. */
export interface SheetTabState {
  active: string;
  selected: Set<string>;
  colors: Map<string, string>;
  /** The tab whose name is open over it, or null. */
  editing: string | null;
  editorRef: RefObject<HTMLDivElement | null>;
  /** The tab being carried, for its dragged look. */
  dragged: string | null;
  /** Where a press on a tab is held, until it moves and becomes a drag. */
  dragRef: RefObject<TabDrag | null>;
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
