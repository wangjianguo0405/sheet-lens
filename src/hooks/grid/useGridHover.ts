import { useEffect, useRef, type RefObject } from "react";

import { cellFontStack, fontString, layoutLines, textWidth } from "@/lib/render/canvasText";
import type { NoteCell } from "@/lib/data/excel";
import type { Point, ScrollPos } from "@/lib/core/geometry";
import type { Freeze } from "@/lib/core/gridSplit";
import {
  CELL_PAD_LEFT,
  CELL_PAD_RIGHT,
  LINE_HEIGHT,
  cellKey,
  spanAt,
  type Extent,
  type Hit,
} from "@/lib/core/gridMetrics";
import type { GridMetrics, SheetLookups, ViewportRefs } from "@/hooks/grid/gridShared";

/** A note's box in screen coordinates, as the grid's own state keeps it. */
export interface GridNoteTip {
  note: NoteCell;
  x: number;
  y: number;
  w: number;
  h: number;
  /** The leader line: the box's corner it starts at, and the cell's it points to. */
  from: Point;
  to: Point;
  /**
   * Where the pointer keeps this note open: the box and the strip between it
   * and the cell. Without the strip, moving from the cell onto the box
   * crosses the neighbour's cells — which, if one of them has a note of its
   * own, would open that one instead.
   */
  guard: { x0: number; y0: number; x1: number; y1: number };
}

const NOTE_BOX_GAP_PX = 15;
const NOTE_BOX_TOP_GAP_PX = 12;
/**
 * A note opens after a short beat rather than the instant the pointer crosses a
 * cell, and closes on the same beat after the pointer leaves — long enough to
 * move from the cell onto its box, which floats just outside the cell. Being
 * over the box cancels the close; leaving it starts the grace again.
 */
const NOTE_HOVER_MS = 300;

export interface UseGridHoverOptions {
  viewport: ViewportRefs;
  scrollRef: RefObject<ScrollPos>;
  metrics: GridMetrics;
  freeze: Freeze;
  /** The sheet's column count, for the note index's keys. */
  sheetExtent: Pick<Extent, "cols">;
  lookups: SheetLookups;
  fontFamily: string | null;
  fontSize: number;
  notesByCell: Map<number, NoteCell>;
  noteBox: (note: NoteCell) => { w: number; h: number } | null;
  showNote: (value: GridNoteTip | null) => void;
  noteTipRef: RefObject<GridNoteTip | null>;
  setTip: (tip: ({ text: string } & Point) | null) => void;
}

/**
 * What the pointer's resting over a cell shows: the note its author left, or —
 * when the cell has none and its text does not fit — the reader's own readout
 * of the whole value. A note wins, and both wait a beat so crossing a cell on
 * the way somewhere else does not flash a box.
 *
 * The pointer hook decides where the pointer is; this decides what that cell
 * has to say, and keeps the note's box open while the pointer crosses from the
 * cell onto it.
 */
export function useGridHover({
  viewport: { viewportRef, zoomRef },
  scrollRef,
  metrics: { headerW, headerH, cols, rows, displayOfRow },
  freeze,
  sheetExtent: { cols: sheetColCount },
  lookups: { mergeAt, cellAt, styleAt },
  fontFamily,
  fontSize,
  notesByCell,
  noteBox,
  showNote,
  noteTipRef,
  setTip,
}: UseGridHoverOptions) {
  const colOffsets = cols.offsets;
  const rowOffsets = rows.offsets;
  /** The cell the hover readout belongs to, so a move within it is free. */
  const hoverKey = useRef<string | null>(null);

  const noteShowTimer = useRef(0);
  const noteHideTimer = useRef(0);
  const cancelNoteHide = () => {
    window.clearTimeout(noteHideTimer.current);
    noteHideTimer.current = 0;
  };
  const scheduleNoteShow = (note: NoteCell) => {
    cancelNoteHide();
    if (noteTipRef.current?.note === note) return;
    window.clearTimeout(noteShowTimer.current);
    noteShowTimer.current = window.setTimeout(() => {
      noteShowTimer.current = 0;
      showNoteFor(note);
    }, NOTE_HOVER_MS);
  };
  const scheduleNoteHide = () => {
    window.clearTimeout(noteShowTimer.current);
    noteShowTimer.current = 0;
    if (!noteTipRef.current) return;
    cancelNoteHide();
    noteHideTimer.current = window.setTimeout(() => {
      noteHideTimer.current = 0;
      showNote(null);
    }, NOTE_HOVER_MS);
  };
  useEffect(
    () => () => {
      window.clearTimeout(noteShowTimer.current);
      window.clearTimeout(noteHideTimer.current);
    },
    [],
  );

  /**
   * The cell's text, but only if it does not fit — canvas has no native
   * `title`, so the DOM renderer's hover readout has to be built here. Only a
   * truncated cell gets one: "the value you cannot see" is the question a hover
   * answers, and reproducing a title on every cell would mean hit-testing and
   * a tooltip for a string that is already on screen.
   */
  const truncatedTextAt = (row: number, col: number): string | null => {
    const text = cellAt(row, col)?.text ?? "";
    if (text === "") return null;
    const style = styleAt(row, col);
    const sizePx = style?.sizePx ?? fontSize;
    const font = fontString(
      cellFontStack(style?.family ?? null, fontFamily),
      sizePx,
      style?.bold ?? false,
      style?.italic ?? false,
    );
    // A cell that shrinks to fit shows all of itself, so there is nothing the
    // hover could be answering.
    if (style?.shrink) return null;
    const available = spanAt(colOffsets, col) - CELL_PAD_LEFT - CELL_PAD_RIGHT;
    if (available <= 0) return text;
    if (style?.wrap) {
      const display = displayOfRow(row);
      if (display < 0) return null;
      const needed = layoutLines(font, text, available, true).length * sizePx * LINE_HEIGHT;
      return needed > spanAt(rowOffsets, display) ? text : null;
    }
    return textWidth(font, text) > available ? text : null;
  };

  /**
   * Shows a note where its author left it, with Excel's leader to the cell.
   * Shared by the pointer moving over a cell and the notes sidebar pointing at
   * one, so both look the same. False when the note's box or cell cannot be
   * placed right now (a hidden row, say). True when it was placed.
   */
  const showNoteFor = (note: NoteCell): boolean => {
    const el = viewportRef.current;
    if (!el) return false;
    const box = noteBox(note);
    const display = displayOfRow(note.row);
    if (!box || display < 0) return false;
    const rect = el.getBoundingClientRect();
    const z = zoomRef.current;
    const w = box.w * z;
    const h = box.h * z;
    // Excel shows a note beside the cell, not at the shape's stored position:
    // the box sits just outside the merged region's top-right corner — 11.25pt
    // across and 9pt up, read off COM while the note was displayed. The shape
    // supplies the size; this supplies the place. With no room on the right it
    // mirrors to the left.
    const merge = mergeAt(note.row, note.col);
    // A cell in a frozen band does not scroll with the rest.
    const cellLeft =
      rect.left +
      (headerW + colOffsets[note.col] - (note.col < freeze.cols ? 0 : scrollRef.current.left)) * z;
    const mergeEnd = merge === null ? undefined : colOffsets[merge.col + merge.cols];
    const cellWidth =
      merge === null || mergeEnd === undefined
        ? spanAt(colOffsets, note.col)
        : mergeEnd - colOffsets[merge.col];
    const cellRight = cellLeft + cellWidth * z;
    const cellTop =
      rect.top +
      (headerH + rowOffsets[display] - (display < freeze.rows ? 0 : scrollRef.current.top)) * z;
    const gapX = NOTE_BOX_GAP_PX * z;
    const right = cellRight + gapX;
    const flip = right + w > rect.left + el.clientWidth;
    const x = flip ? cellLeft - gapX - w : right;
    const y = cellTop - NOTE_BOX_TOP_GAP_PX * z;
    // The leader always points at the cell's own mark — its top-right corner —
    // whichever side the box had to take.
    const from = { x: flip ? x + w : x, y };
    const to = { x: cellRight, y: cellTop };
    const guard = flip
      ? { x0: x, y0: y, x1: cellLeft, y1: y + h }
      : { x0: cellRight, y0: y, x1: x + w, y1: y + h };
    showNote({ note, x, y, w, h, from, to, guard });
    return true;
  };

  /** What a pointer resting on `hit` (or on nothing) shows. */
  const updateHover = (hit: Hit, clientX: number, clientY: number) => {
    // A note's box is click-through, so a pointer over it is still "over" the
    // cell beneath — which would close the box the moment it was reached. Keep
    // it while the pointer is inside it, or in the strip between it and its
    // cell: crossing that strip is how the pointer gets from one to the other,
    // and the cells it crosses may carry notes of their own.
    const open = noteTipRef.current;
    if (
      open &&
      clientX >= open.guard.x0 &&
      clientX <= open.guard.x1 &&
      clientY >= open.guard.y0 &&
      clientY <= open.guard.y1
    ) {
      cancelNoteHide();
      return;
    }
    const key = hit?.kind === "cell" ? `${hit.row}:${hit.col}` : null;
    // Moving within one cell must not touch React at all.
    if (key === hoverKey.current) return;
    hoverKey.current = key;
    const el = viewportRef.current;
    if (!el || !hit || hit.kind !== "cell") {
      setTip(null);
      scheduleNoteHide();
      return;
    }
    // A note comes first: Excel opens it on hover, and the truncated-text
    // readout is this reader's own aid, so it waits.
    // A merged region is one cell to Excel, so hovering any part of it is
    // hovering the anchor that carries the note.
    const merge = mergeAt(hit.row, hit.col);
    const note = notesByCell.get(
      cellKey(sheetColCount, merge ? merge.row : hit.row, merge ? merge.col : hit.col),
    );
    if (note) {
      scheduleNoteShow(note);
      setTip(null);
      return;
    }
    scheduleNoteHide();
    const text = truncatedTextAt(hit.row, hit.col);
    const display = displayOfRow(hit.row);
    if (!text || display < 0) {
      setTip(null);
      return;
    }
    const rect = el.getBoundingClientRect();
    const z = zoomRef.current;
    setTip({
      text,
      x:
        rect.left +
        (headerW + colOffsets[hit.col] - (hit.col < freeze.cols ? 0 : scrollRef.current.left)) * z,
      y:
        rect.top +
        (headerH + rowOffsets[display] - (display < freeze.rows ? 0 : scrollRef.current.top)) * z +
        spanAt(rowOffsets, display) * z,
    });
  };

  /** The pointer left the sheet: put the readout and any note away. */
  const clearHover = () => {
    hoverKey.current = null;
    setTip(null);
    scheduleNoteHide();
  };

  return { updateHover, clearHover, showNoteFor };
}
