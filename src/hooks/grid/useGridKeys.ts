import type { KeyboardEvent, RefObject } from "react";

import type { DataValidation } from "@/lib/data/excel";
import { OVERSCAN_ROWS, indexAt, type Extent } from "@/lib/core/gridMetrics";
import {
  activeArea,
  colsBetween,
  rowsBetween,
  selectionAnchor,
  spanOfArea,
  type Selection,
} from "@/lib/model/selection";
import type {
  GridMetrics,
  HiddenLines,
  SelectCommands,
  SheetLookups,
  ViewportRefs,
} from "@/hooks/grid/gridShared";

export interface UseGridKeysOptions {
  /** How many rows and columns the sheet has; Ctrl+End and End take the last of them. */
  sheetExtent: Extent;
  /** How far the scroller reaches, blank area included — the cursor's clamp. */
  rowCount: number;
  colCount: number;
  baseRowH: number;
  metrics: GridMetrics;
  viewport: ViewportRefs;
  selection: Selection;
  selectCommands: SelectCommands;
  lookups: Pick<SheetLookups, "mergeAt">;
  hidden: HiddenLines;
  dropdownRuleAt: (row: number, col: number) => DataValidation | null;
  openValueList: (
    rule: DataValidation,
    row: number,
    col: number,
    trigger: "pointer" | "keyboard",
  ) => void;
  /** The in-cell list, when it is up. */
  valueList: {
    open: boolean;
    trigger: RefObject<"pointer" | "keyboard">;
    return: RefObject<HTMLElement | null>;
    ref: RefObject<HTMLDivElement | null>;
  };
  /** Ctrl+PageUp/PageDown, which walk the workbook's sheets. */
  onSheetStep?: (delta: number) => void;
  jumpToEdge: (dir: "up" | "down" | "left" | "right", extend: boolean) => Promise<void>;
  copySelection: () => Promise<void>;
}

/**
 * The sheet's own keys: the cursor walk with Excel's rules for merges, hidden
 * rows and whole-row/column runs, the Ctrl jumps, Shift+Space/Ctrl+Space and
 * the Alt+Down list. Ctrl+C is here because the selection is what it copies.
 *
 * It is one handler rather than several because the branches overlap — Shift
 * means "grow" to an arrow and "reverse" to Enter — and the order they are
 * tried in is the rule.
 */
export function useGridKeys({
  sheetExtent: { rows: sheetRowCount, cols: sheetColCount },
  rowCount,
  colCount,
  baseRowH,
  metrics: { cols, headerW, headerH, displayOfRow },
  viewport: { viewportRef, zoomRef },
  selection,
  selectCommands: { onSelect, select, rangeWithMerges },
  lookups: { mergeAt },
  hidden: { rows: hiddenRows, cols: hiddenCols },
  dropdownRuleAt,
  openValueList,
  valueList: {
    open: valueListOpen,
    trigger: valueListTrigger,
    return: valueListReturn,
    ref: valueListRef,
  },
  onSheetStep,
  jumpToEdge,
  copySelection,
}: UseGridKeysOptions) {
  const colOffsets = cols.offsets;
  const handleKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "c") {
      event.preventDefault();
      void copySelection();
      return;
    }

    // The cursor is free to walk out into the blank area past the data, as it
    // is in Excel, so it is clamped to what the scroller holds. Ctrl+End and
    // End still mean the sheet's own last cell, which is what `lastRow` and
    // `lastCol` are for.
    const clampRow = (r: number) => Math.min(rowCount - 1, Math.max(0, r));
    const clampCol = (c: number) => Math.min(colCount - 1, Math.max(0, c));
    const lastRow = Math.max(0, sheetRowCount - 1);
    const lastCol = Math.max(0, sheetColCount - 1);
    const el = viewportRef.current;
    const z = zoomRef.current;
    const visible = el ? Math.floor((el.clientHeight / z - headerH) / baseRowH) : 20;
    const page = Math.max(1, visible - 2 * OVERSCAN_ROWS);
    // A Ctrl+clicked selection answers the arrows as its active cell alone: the
    // other areas come off with the first press, as they do in Excel. The two
    // cells a move is measured from are not the same one: the anchor is Excel's
    // active cell — where a plain move leaves from, and where a block stays
    // pinned — and the edge is the end Shift keeps walking, which is what lets
    // repeated presses accumulate and a press back retrace.
    const anchor = selectionAnchor(selection);
    const shown: Selection =
      selection.kind === "areas" ? { kind: "cell", row: anchor.row, col: anchor.col } : selection;
    /**
     * A merged cell's far corner is where Shift walks from: pressing Shift+Right
     * on a merged `B2:C3` has to reach `D`, and stepping one column past the
     * anchor would land inside the merge and select nothing new.
     */
    const anchorMerge = shown.kind === "range" ? null : mergeAt(anchor.row, anchor.col);
    const edge =
      shown.kind === "range"
        ? shown.edge
        : anchorMerge
          ? {
              row: anchorMerge.row + anchorMerge.rows - 1,
              col: anchorMerge.col + anchorMerge.cols - 1,
            }
          : anchor;

    // Ctrl belongs to the sheet rather than the cursor: Excel jumps to the two
    // corners with Ctrl+Home/End and steps between sheets with Ctrl+PageUp/Down.
    // Ahead of the row and column branches, so a whole-row selection answers to
    // them too — those branches return early for anything but an arrow key.
    if (event.ctrlKey || event.metaKey) {
      // Ctrl+A is not handled here: it belongs to the sheet wherever the focus
      // happens to be, so it lives on `window` below.
      switch (event.key) {
        case "Home":
          // Shift turns the jump into an extension, as it does for the arrows:
          // Excel's Ctrl+Shift+Home takes the block back to A1 rather than
          // dropping the block and landing on it.
          if (event.shiftKey) onSelect(rangeWithMerges(anchor, { row: 0, col: 0 }));
          else select(0, 0);
          break;
        case "End":
          if (event.shiftKey) onSelect(rangeWithMerges(anchor, { row: lastRow, col: lastCol }));
          else select(lastRow, lastCol);
          break;
        case " ":
          // Ctrl+Space takes the whole columns the selection spans.
          {
            const span = spanOfArea(activeArea(selection), false);
            if (span) onSelect(colsBetween(span[0], span[1]));
          }
          break;
        case "PageUp":
          onSheetStep?.(-1);
          break;
        case "PageDown":
          onSheetStep?.(1);
          break;
        // Excel's jump to the edge of the data, which the whole-row and
        // whole-column branches below never see — they answer this branch's
        // arrows as an ordinary one-cell move.
        case "ArrowUp":
        case "ArrowDown":
        case "ArrowLeft":
        case "ArrowRight": {
          const dir =
            event.key === "ArrowUp"
              ? "up"
              : event.key === "ArrowDown"
                ? "down"
                : event.key === "ArrowLeft"
                  ? "left"
                  : "right";
          void jumpToEdge(dir, event.shiftKey);
          break;
        }
        default:
          return;
      }
      event.preventDefault();
      return;
    }

    // Shift+Space takes the whole rows the selection spans, the way Excel's
    // does. A plain Space is no key of the sheet's — and must not scroll the
    // grid away under the cursor, which is what a focused scroller would
    // otherwise do with it.
    if (event.key === " ") {
      if (event.shiftKey) {
        const span = spanOfArea(activeArea(selection), true);
        if (span) onSelect(rowsBetween(span[0], span[1]));
      }
      event.preventDefault();
      return;
    }

    // Alt+Down: Excel's way to a list-validated cell's choices. Read from the
    // cell, not the caret, so B2 can move down while B1 is highlighted.
    if (event.altKey && event.key === "ArrowDown") {
      const at = activeArea(selection);
      if (at.kind === "cell") {
        const rule = dropdownRuleAt(at.row, at.col);
        if (rule) {
          event.preventDefault();
          valueListTrigger.current = "keyboard";
          valueListReturn.current = viewportRef.current;
          valueListRef.current?.focus({ preventScroll: true });
          if (!valueListOpen) openValueList(rule, at.row, at.col, "keyboard");
          return;
        }
      }
    }

    // Alt+PageUp / PageDown: a screen left or right. The cursor lands on the
    // same row one page over, and the view follows it there — which is the only
    // sideways page there is, the wheel's Shift being a scroll rather than a
    // move.
    if (event.altKey && (event.key === "PageUp" || event.key === "PageDown")) {
      const across = el ? Math.max(1, el.clientWidth / z - headerW) : 0;
      const dir = event.key === "PageDown" ? 1 : -1;
      const from = selectionAnchor(selection);
      const x = (colOffsets[from.col] ?? 0) + dir * across;
      select(from.row, clampCol(indexAt(colOffsets, x)));
      event.preventDefault();
      return;
    }

    // A run of whole rows keeps its own axis: the arrows slide it, Shift grows
    // it from the end that was walking, and Home/End collapse it to a cell on
    // the active row.
    //
    // The slide's step has to keep the *whole* run on the sheet. Clamping the
    // top alone let 27:29 slide onto row 31 of a 30-row sheet.
    if (shown.kind === "row") {
      const slide = (next: number) => {
        const step = Math.max(
          -shown.row,
          Math.min(rowCount - shown.row - shown.rows, next - shown.row),
        );
        onSelect(rowsBetween(shown.anchor + step, shown.edge + step));
      };
      const grow = (next: number) => onSelect(rowsBetween(shown.anchor, clampRow(next)));
      switch (event.key) {
        case "ArrowUp":
          if (event.shiftKey) grow(shown.edge - 1);
          else slide(shown.row - 1);
          break;
        case "ArrowDown":
          if (event.shiftKey) grow(shown.edge + 1);
          else slide(shown.row + 1);
          break;
        case "PageUp":
          if (event.shiftKey) grow(shown.edge - page);
          else slide(shown.row - page);
          break;
        case "PageDown":
          if (event.shiftKey) grow(shown.edge + page);
          else slide(shown.row + page);
          break;
        case "Home":
          select(shown.anchor, 0);
          break;
        case "End":
          select(shown.anchor, lastCol);
          break;
        case "Enter":
          // Enter walks a run of rows down one, as it walks a cell down one.
          if (event.shiftKey) grow(shown.edge - 1);
          else slide(shown.row + 1);
          break;
        default:
          return;
      }
      event.preventDefault();
      return;
    }
    if (shown.kind === "column") {
      const slide = (next: number) => {
        const step = Math.max(
          -shown.col,
          Math.min(colCount - shown.col - shown.cols, next - shown.col),
        );
        onSelect(colsBetween(shown.anchor + step, shown.edge + step));
      };
      const grow = (next: number) => onSelect(colsBetween(shown.anchor, clampCol(next)));
      switch (event.key) {
        case "ArrowLeft":
          if (event.shiftKey) grow(shown.edge - 1);
          else slide(shown.col - 1);
          break;
        case "ArrowRight":
          if (event.shiftKey) grow(shown.edge + 1);
          else slide(shown.col + 1);
          break;
        // A column has no vertical page of its own to move by; PageUp and
        // PageDown scroll, which the wheel already does.
        case "Home":
          select(0, shown.anchor);
          break;
        case "End":
          select(lastRow, shown.anchor);
          break;
        case "Tab":
          // Tab walks a run of columns right one, as it walks a cell right one.
          if (event.shiftKey) grow(shown.edge - 1);
          else slide(shown.col + 1);
          break;
        default:
          return;
      }
      event.preventDefault();
      return;
    }

    // Shift extends a block rather than collapsing to a cell, walking its edge
    // from where it already is — so repeated presses accumulate, a press back
    // retraces, and the block stays pinned at the anchor throughout. A plain
    // press leaves from the anchor instead, which is Excel's active cell, and
    // collapses the block to whatever cell it lands on.
    const step = event.shiftKey ? edge : anchor;
    /**
     * A merged cell is one cell: a step that lands inside it again would be
     * snapped back to its anchor and move nowhere. Excel steps to the cell
     * just past the region on that side (merged `B2:C3`: Right lands on D2,
     * Down on B4, and the walk keys go the same way), keeping the other axis
     * on the anchor's own row/column.
     */
    const pastMerge = (row: number, col: number) => {
      const target = { row: clampRow(row), col: clampCol(col) };
      const merge = mergeAt(anchor.row, anchor.col);
      if (merge) {
        if (row > anchor.row) target.row = Math.max(target.row, merge.row + merge.rows);
        else if (row < anchor.row) target.row = Math.min(target.row, merge.row - 1);
        if (col > anchor.col) target.col = Math.max(target.col, merge.col + merge.cols);
        else if (col < anchor.col) target.col = Math.min(target.col, merge.col - 1);
        target.row = clampRow(target.row);
        target.col = clampCol(target.col);
      }
      return target;
    };
    const moveTo = (row: number, col: number) => {
      if (event.shiftKey) {
        onSelect(rangeWithMerges(anchor, { row: clampRow(row), col: clampCol(col) }));
        return;
      }
      const target = pastMerge(row, col);
      select(target.row, target.col);
    };

    /** A row the grid leaves out: the file's own `hidden`, or a filter's. */
    const offScreenRow = (row: number) =>
      row >= 0 && row < sheetRowCount && (hiddenRows.has(row) || displayOfRow(row) < 0);
    const stillShownRow = (from: number, dir: 1 | -1) => {
      let row = from + dir;
      while (offScreenRow(row)) row += dir;
      return row < 0 ? from : row;
    };
    const stillShownCol = (from: number, dir: 1 | -1) => {
      let col = from + dir;
      while (col >= 0 && col < sheetColCount && hiddenCols.has(col)) col += dir;
      return col < 0 ? from : col;
    };

    switch (event.key) {
      // Excel steps over a row or column that is not on screen — one the file
      // hid, or one a filter took out — and lands on the next that is. With
      // nothing shown in that direction the cursor stays put rather than
      // moving into a row the grid never draws, which read as the arrow key
      // doing nothing at all.
      case "ArrowUp":
        moveTo(stillShownRow(step.row, -1), step.col);
        break;
      case "ArrowDown":
        moveTo(stillShownRow(step.row, 1), step.col);
        break;
      case "ArrowLeft":
        moveTo(step.row, stillShownCol(step.col, -1));
        break;
      case "ArrowRight":
        moveTo(step.row, stillShownCol(step.col, 1));
        break;
      case "PageUp":
        moveTo(step.row - page, step.col);
        break;
      case "PageDown":
        moveTo(step.row + page, step.col);
        break;
      case "Home":
        moveTo(step.row, 0);
        break;
      case "End":
        moveTo(step.row, lastCol);
        break;
      // Excel's own walk keys. They leave from the active cell whatever Shift
      // is doing — Shift here reverses the direction rather than growing the
      // block, which is what it means everywhere else on the sheet.
      case "Enter": {
        const to = pastMerge(anchor.row + (event.shiftKey ? -1 : 1), anchor.col);
        select(to.row, to.col);
        break;
      }
      case "Tab": {
        const to = pastMerge(anchor.row, anchor.col + (event.shiftKey ? -1 : 1));
        select(to.row, to.col);
        break;
      }
      default:
        return;
    }
    event.preventDefault();
  };

  return handleKeyDown;
}
