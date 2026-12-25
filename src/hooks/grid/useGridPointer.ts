import {
  useCallback,
  useEffect,
  useRef,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";

import type { Point, ScrollPos } from "@/lib/core/geometry";
import {
  MAX_COL_W,
  RESIZE_HANDLE,
  indexAt,
  spanAt,
  type Extent,
  type Hit,
} from "@/lib/core/gridMetrics";
import type { PaneId } from "@/lib/core/gridSplit";
import { SPLIT_BAR } from "@/lib/core/gridSplit";
import type { PaintLayers } from "@/lib/render/gridView";
import {
  colsBetween,
  rowsBetween,
  selectionAnchor,
  selectionCovers,
  toggleArea,
  withArea,
  type Area,
  type Selection,
} from "@/lib/model/selection";
import type {
  GridMetrics,
  HiddenLines,
  SelectCommands,
  SheetLookups,
  SplitState,
  ViewportRefs,
} from "@/hooks/grid/gridShared";

/** What a drag-select is anchored on, and whether it has moved off it yet. */
type DragAnchor =
  | { kind: "cell"; row: number; col: number; dragged: boolean }
  | { kind: "row"; row: number; dragged: boolean }
  | { kind: "column"; col: number; dragged: boolean };

interface LineState {
  hidden: boolean;
  /** The width or height this gesture last wrote; meaningless while hidden. */
  width: number;
}

interface ResizeDrag {
  kind: "col" | "row";
  index: number;
  /** The grabbed border's client position when the gesture began. */
  edge: number;
  start: number;
  /** The width or height the grabbed line started with. */
  size: number;
  /** Whether the gesture has already handed the undo stack its step. */
  recorded: boolean;
  /**
   * `cascade`: a single line dragged past zero hides and carries on through the
   * lines before it, the way Excel does; `group`: a selected run widens or
   * narrows together; `reveal`: a hidden line is pulled back out of its border.
   */
  mode: "cascade" | "group" | "reveal";
  /** The selected run a `group` drag sizes together. */
  group: number[];
  /** Lines hidden before the gesture began; a cascade steps over them. */
  hiddenStart: ReadonlySet<number>;
  /** Each touched line's size before the drag, so dragging back undoes it. */
  originals: Map<number, number>;
  /** What the gesture last wrote, per line, so unchanged writes are skipped. */
  applied: Map<number, LineState>;
  /** The viewport's scroll at the gesture's start, so edge scrolling counts as movement. */
  startScrollLeft: number;
  startScrollTop: number;
}

export interface ResizeGuide {
  kind: "col" | "row";
  /** The dragged line's target width or height, in sheet pixels. */
  size: number;
  /** The viewport's box in client pixels, which the rule spans. */
  left: number;
  top: number;
  right: number;
  bottom: number;
  /** The rule's position across its axis, in client pixels. */
  at: number;
  /** Where the tooltip sits beside the pointer, in client pixels. */
  x: number;
  y: number;
}

export interface UseGridPointerOptions {
  viewport: ViewportRefs;
  /** The pane a point is over, filled in here for the native wheel listener. */
  paneAtRef: RefObject<(x: number, y: number) => PaneId>;
  scrollRef: RefObject<ScrollPos>;
  split: Pick<SplitState, "splitGeometry">;
  metrics: GridMetrics;
  /** How many rows and columns the sheet has — the select-all corner takes all of them. */
  sheetExtent: Extent;
  /** Tells one sheet from another, so a switch cancels a grip mid-drag. */
  sheetKey: string;
  /** The rows and columns hidden when the gesture starts, for drag reveal/hide. */
  hidden: HiddenLines;
  selection: Selection;
  selectCommands: SelectCommands;
  lookups: Pick<SheetLookups, "mergeAt">;
  hitAt: (clientX: number, clientY: number) => Hit;
  /** The rows or columns a heading's menu acts on, as an inclusive [first, last] sheet range. */
  headerSpan: (kind: "row" | "col") => [number, number] | null;
  aimMenuAt: (target: { kind: "row" | "col"; index: number } | null) => void;
  onMiniToolbar?: (at: Point | null) => void;
  setSplitFocus: (pane: PaneId) => void;
  /** Opens the in-cell list when the press landed on its arrow; true means the press was consumed. */
  handleDropdownPress: (clientX: number, clientY: number) => boolean;
  /** True when a grouping button is under the point, without acting on it. */
  outlineAt: (clientX: number, clientY: number) => boolean;
  /** Toggles the grouping button under the point; true means one was there and acted on. */
  pressOutline: (clientX: number, clientY: number) => boolean;
  schedule: (layers: PaintLayers) => void;
  onEdit?: () => void;
  /** A plain click landed on a cell the sheet links somewhere; Excel follows it. */
  onHyperlink?: (row: number, col: number) => void;
  /** The rule and width readout shown while a gutter border is being dragged. */
  onResizeGuide?: (guide: ResizeGuide | null) => void;
  /** The grip's own writes and the fits, so a pointer drag speaks of widths and heights. */
  editors: {
    resizeColumns: (indices: number[], width: number) => void;
    resizeRows: (indices: number[], height: number) => void;
    setLinesHidden: (kind: "col" | "row", indices: number[], hidden: boolean) => void;
    openEditor: (row: number, col: number) => void;
    autofitColumn: (index: number) => void;
    autofitRows: (indices: number[]) => void;
  };
  /** What the pointer resting on a hit (or on nothing) shows. */
  updateHover: (hit: Hit, clientX: number, clientY: number) => void;
  /** The pointer left the sheet: put the readout and any note away. */
  clearHover: () => void;
}

/**
 * What the pointer does on the sheet: selecting by click, shift-click and
 * drag (the drag carrying on past an edge of the viewport), the gutter grips
 * that resize columns and rows, the right-click that aims the menus, and the
 * hover that shows a truncated value or an authored note.
 *
 * Everything here is a gesture over the sheet's geometry; what a gesture means
 * — which selection it makes, which menu it opens, how a column is fitted — is
 * passed in. The state the gestures share (the drag anchor, the pointer, the
 * frame that carries a drag on) lives here, since nothing else reads it.
 */
export function useGridPointer({
  viewport: { viewportRef, zoomRef },
  paneAtRef,
  scrollRef,
  split: { splitGeometry },
  metrics: { headerW, headerH, displayRowCount, displayOfRow, sheetRowOf, cols, rows },
  sheetExtent: { rows: sheetRowCount, cols: sheetColCount },
  sheetKey,
  hidden: { cols: hiddenCols, rows: hiddenRows },
  selection,
  selectCommands: { onSelect, select, rangeWithMerges },
  lookups: { mergeAt },
  hitAt,
  headerSpan,
  aimMenuAt,
  onMiniToolbar,
  setSplitFocus,
  handleDropdownPress,
  outlineAt,
  pressOutline,
  schedule,
  onEdit,
  onHyperlink,
  onResizeGuide,
  editors: { resizeColumns, resizeRows, setLinesHidden, openEditor, autofitColumn, autofitRows },
  updateHover,
  clearHover,
}: UseGridPointerOptions) {
  const colOffsets = cols.offsets;
  const rowOffsets = rows.offsets;
  /**
   * A drag-select in progress, and whether it has moved.
   *
   * The anchor is a cell, a whole row or a whole column, because a drag that
   * starts on a gutter picks rows or columns — dragging one row header down is
   * how a run like `3:7` is made by mouse, and only that end moves.
   */
  const rangeDrag = useRef<DragAnchor | null>(null);
  /**
   * The selection a Ctrl+drag is adding to, if that is what this drag is.
   *
   * Held here rather than read as it goes, because each move redraws the block
   * being pulled out from scratch: adding to the selection as it stands would
   * pile up one area per pointer event.
   */
  const dragBase = useRef<Selection | null>(null);
  /** Where the pointer last was, which a drag keeps reading after it leaves. */
  const dragPointer = useRef<Point | null>(null);
  /** The frame that carries a drag on past the edge of the viewport. */
  const autoScroll = useRef(0);
  /** Set when such a drag ends, so its closing click cannot collapse the block. */
  const suppressClick = useRef(false);
  /** Set by a press on an outline button, whose closing click is not a select. */
  const outlinePress = useRef(false);
  /** The column or row grip being dragged. */
  const drag = useRef<ResizeDrag | null>(null);
  /** Where that resize pointer last was, and the frame scrolling it at an edge. */
  const resizePointer = useRef<Point | null>(null);
  const resizeAutoScroll = useRef(0);
  const dragTo = useCallback(
    (anchor: DragAnchor, hit: Exclude<Hit, null>): Area | null => {
      if (hit.kind === "corner") return null;
      if (anchor.kind === "cell") {
        if (hit.kind !== "cell") return null;
        if (hit.row === anchor.row && hit.col === anchor.col) return null;
        return rangeWithMerges(anchor, hit);
      }
      if (anchor.kind === "row") {
        const row = hit.kind === "colHeader" ? -1 : hit.row;
        return row < 0 || row === anchor.row ? null : rowsBetween(anchor.row, row);
      }
      const col = hit.kind === "rowHeader" ? -1 : hit.col;
      return col < 0 || col === anchor.col ? null : colsBetween(anchor.col, col);
    },
    [rangeWithMerges],
  );

  /**
   * Carries a drag on while the pointer is held past an edge of the viewport.
   *
   * The browser does not scroll a div for you when a drag leaves it, and the
   * pointer soon stops being over a cell at all, so without this a block can
   * never be dragged past what is on screen — Excel grows it a row at a time
   * instead. The selection is re-derived from the pointer pinned to the edge,
   * which is the row or column the block has reached.
   */
  const runAutoScroll = useCallback(() => {
    autoScroll.current = 0;
    const el = viewportRef.current;
    const anchor = rangeDrag.current;
    const point = dragPointer.current;
    if (!el || !anchor || !point) return;

    const rect = el.getBoundingClientRect();
    const z = zoomRef.current;
    const left = rect.left + headerW * z;
    const top = rect.top + headerH * z;
    const right = rect.left + el.clientWidth;
    const bottom = rect.top + el.clientHeight;

    // How far past an edge the pointer is; zero while it is inside.
    const over = (value: number, low: number, high: number) =>
      value < low ? value - low : value > high ? value - high : 0;
    const dx = over(point.x, left, right);
    const dy = over(point.y, top, bottom);

    if (dx !== 0 || dy !== 0) {
      // The further out it is held, the faster it goes, up to about half a row
      // or column a frame.
      const speed = (delta: number) => Math.max(-40, Math.min(40, delta * 0.6));
      const beforeTop = el.scrollTop;
      const beforeLeft = el.scrollLeft;
      el.scrollLeft += speed(dx);
      el.scrollTop += speed(dy);

      if (el.scrollTop !== beforeTop || el.scrollLeft !== beforeLeft) {
        scrollRef.current = { top: el.scrollTop / z, left: el.scrollLeft / z };
        schedule("both");

        const hit = hitAt(
          Math.max(left + 1, Math.min(right - 1, point.x)),
          Math.max(top + 1, Math.min(bottom - 1, point.y)),
        );
        const next = hit ? dragTo(anchor, hit) : null;
        if (next) {
          anchor.dragged = true;
          const base = dragBase.current;
          onSelect(base ? withArea(base, next) : next);
        }
      }
    }

    autoScroll.current = requestAnimationFrame(runAutoScroll);
  }, [dragTo, hitAt, onSelect, schedule, headerW, headerH, viewportRef, zoomRef, scrollRef]);

  /**
   * Which pane a point is over, for the pointer's own purposes: the pane it
   * scrolls and the one the keyboard follows.
   */
  const paneAt = useCallback(
    (clientX: number, clientY: number): PaneId => {
      if (!splitGeometry) return "br";
      const el = viewportRef.current;
      if (!el) return "br";
      const rect = el.getBoundingClientRect();
      const z = zoomRef.current;
      const px = clientX - rect.left;
      const py = clientY - rect.top;
      const hasX = splitGeometry.x > headerW;
      const hasY = splitGeometry.y > headerH;
      const right = hasX && px >= (splitGeometry.x + SPLIT_BAR) * z;
      const bottom = hasY && py >= (splitGeometry.y + SPLIT_BAR) * z;
      if (hasX && hasY) return right ? (bottom ? "br" : "tr") : bottom ? "bl" : "tl";
      if (hasX) return right ? "br" : "tl";
      if (hasY) return bottom ? "br" : "tl";
      return "br";
    },
    [splitGeometry, headerW, headerH, viewportRef, zoomRef],
  );
  paneAtRef.current = paneAt;

  const handleClick = (event: ReactMouseEvent<HTMLDivElement>) => {
    setSplitFocus(paneAt(event.clientX, event.clientY));
    if (outlinePress.current) {
      outlinePress.current = false;
      return;
    }
    if (suppressClick.current) {
      suppressClick.current = false;
      return;
    }
    const hit = hitAt(event.clientX, event.clientY);
    if (!hit) return;
    const add = event.ctrlKey || event.metaKey;
    // Excel's select-all square: the whole sheet, as Ctrl+A ends up doing.
    if (hit.kind === "corner") {
      onSelect(rowsBetween(0, sheetRowCount - 1));
      return;
    }
    if (hit.kind === "cell") {
      // A Ctrl+click adds what it landed on to the selection rather than moving
      // there — and takes off the area it landed inside of, the whole of that
      // area rather than the part of it pointed at, which is how Excel lets a
      // block be picked up and then put back.
      if (add) {
        const merge = mergeAt(hit.row, hit.col);
        const row = merge ? merge.row : hit.row;
        const col = merge ? merge.col : hit.col;
        onSelect(toggleArea(selection, { kind: "cell", row, col }, { kind: "cell", row, col }));
        return;
      }
      // Shift extends the block from the cell it is pinned at: the anchor is
      // the pivot, so the same corner keeps growing and a click back inside the
      // block redraws it smaller rather than taking a corner off.
      if (event.shiftKey) {
        // A run of whole rows or columns stays a run when a cell is clicked: the
        // whole line that cell is on joins it, the way the next header would.
        if (selection.kind === "row") {
          onSelect(rowsBetween(selection.anchor, hit.row));
        } else if (selection.kind === "column") {
          onSelect(colsBetween(selection.anchor, hit.col));
        } else {
          onSelect(rangeWithMerges(selectionAnchor(selection), { row: hit.row, col: hit.col }));
        }
        return;
      }
      select(hit.row, hit.col);
      // A plain click on a linked cell follows it, the way Excel's does; the
      // Ctrl- and Shift-clicks above keep selecting instead.
      onHyperlink?.(hit.row, hit.col);
    } else if (add) {
      // A gutter takes a whole line into the selection, on its own or off it.
      if (hit.kind === "rowHeader") {
        onSelect(
          toggleArea(selection, rowsBetween(hit.row, hit.row), {
            kind: "row",
            row: hit.row,
            col: 0,
          }),
        );
      } else {
        onSelect(
          toggleArea(selection, colsBetween(hit.col, hit.col), {
            kind: "column",
            row: 0,
            col: hit.col,
          }),
        );
      }
    } else {
      // Shift grows the run from the row or column the selection is anchored
      // on, the way it grows a block from its anchor cell — so a run is made by
      // picking one end and shift-clicking the other.
      const from = selectionAnchor(selection);
      if (hit.kind === "rowHeader") {
        const anchor = selection.kind === "row" ? selection.anchor : from.row;
        onSelect(event.shiftKey ? rowsBetween(anchor, hit.row) : rowsBetween(hit.row, hit.row));
      } else {
        const anchor = selection.kind === "column" ? selection.anchor : from.col;
        onSelect(event.shiftKey ? colsBetween(anchor, hit.col) : colsBetween(hit.col, hit.col));
      }
    }
  };

  const handleDoubleClick = (event: ReactMouseEvent<HTMLDivElement>) => {
    // A double-click on a boundary fits what it bounds, which is Excel's way
    // and why the row is tested for first: a row answers only on its edge —
    // where the pointer was already being read as a resize — while a column
    // answers anywhere on its header.
    const target = resizeTargetAt(event.clientX, event.clientY);
    if (target?.kind === "row") {
      autofitRows(rowsForResize(target.index));
      return;
    }
    const hit = hitAt(event.clientX, event.clientY);
    if (hit?.kind === "colHeader") {
      autofitColumn(hit.col);
      return;
    }
    // A cell with text in it opens that text for reading. An empty one has
    // nothing to offer, so it stays an ordinary double-click.
    if (hit?.kind === "cell") openEditor(hit.row, hit.col);
  };

  /**
   * A right-click moves the cursor to what is under the pointer before the menu
   * opens, the way Excel does — so the colour it asks for lands on the cell that
   * was pointed at rather than wherever the cursor happened to be. A press
   * inside the block already selected leaves it alone, which is how a whole
   * block is shaded by right-clicking any one of its cells.
   */
  const handleContextMenu = (event: ReactMouseEvent<HTMLDivElement>) => {
    const hit = hitAt(event.clientX, event.clientY);
    if (!hit || hit.kind === "corner") {
      aimMenuAt(null);
      onMiniToolbar?.(null);
      return;
    }
    if (hit.kind === "cell") {
      aimMenuAt(null);
      if (!selectionCovers(selection, hit.row, hit.col)) select(hit.row, hit.col);
      onMiniToolbar?.({ x: event.clientX, y: event.clientY });
      return;
    }
    // A heading's menu acts on the run, not on one cell, so the mini toolbar
    // (Excel's formatting strip) stays away.
    onMiniToolbar?.(null);
    // A press inside what is selected leaves it alone — a run of whole rows, or
    // a block of cells whose rows the heading then acts on — so a whole stretch
    // can be coloured at once by right-clicking any part of it. A press
    // anywhere else takes the whole heading, which is what makes the colour
    // land on the row rather than on one cell of it.
    if (hit.kind === "rowHeader") {
      aimMenuAt({ kind: "row", index: hit.row });
      const span = headerSpan("row");
      if (!span || hit.row < span[0] || hit.row > span[1]) {
        onSelect(rowsBetween(hit.row, hit.row));
      }
      return;
    }
    aimMenuAt({ kind: "col", index: hit.col });
    const span = headerSpan("col");
    if (!span || hit.col < span[0] || hit.col > span[1]) {
      onSelect(colsBetween(hit.col, hit.col));
    }
  };

  const handlePointerDown = (event: ReactPointerEvent<HTMLDivElement>) => {
    suppressClick.current = false;
    outlinePress.current = false;
    // Every shortcut in the key handler needs the viewport focused, and a press
    // on the sheet is the moment to take it back. Sheet switches give it focus
    // already, but a press that landed elsewhere — the search box, a toolbar
    // button — left Ctrl+A selecting the page's DOM instead of the sheet.
    viewportRef.current?.focus({ preventScroll: true });
    setSplitFocus(paneAt(event.clientX, event.clientY));
    // And the page's own select-all leaves its highlight behind; nothing on the
    // sheet is a text selection, so a press clears it.
    window.getSelection()?.removeAllRanges();
    if (event.button !== 0) return;
    // Excel's in-cell dropdown: a press on the arrow opens the choices and does
    // not move the selection. The button overhangs the *next* column, so the
    // click that follows the release would otherwise land there and take the
    // selection with it; it is consumed here instead.
    if (handleDropdownPress(event.clientX, event.clientY)) {
      event.preventDefault();
      suppressClick.current = true;
      return;
    }
    // A press on a grouping button toggles that group and moves nothing else.
    if (pressOutline(event.clientX, event.clientY)) {
      event.preventDefault();
      // The click that follows the release would otherwise select the row or
      // column the button sits on; a button is chrome, not a header.
      outlinePress.current = true;
      suppressClick.current = true;
      return;
    }
    const hit = hitAt(event.clientX, event.clientY);
    if (!hit || hit.kind === "corner") return;
    // An anchor on a gutter picks a run of rows or columns; one on a cell runs a
    // block selection. Both are armed here and resolved by the closing click if
    // the pointer never moves off the anchor.
    if (hit.kind === "rowHeader") {
      rangeDrag.current = { kind: "row", row: hit.row, dragged: false };
    } else if (hit.kind === "colHeader") {
      rangeDrag.current = { kind: "column", col: hit.col, dragged: false };
    } else {
      // Armed at the region's own top-left, as a click is: a block dragged out
      // of a merged cell has to start where Excel says it started, or the
      // region the pointer went down inside is left out of it.
      const merge = mergeAt(hit.row, hit.col);
      rangeDrag.current = {
        kind: "cell",
        row: merge ? merge.row : hit.row,
        col: merge ? merge.col : hit.col,
        dragged: false,
      };
    }
    dragPointer.current = { x: event.clientX, y: event.clientY };
    // Ctrl pulls a block out *beside* what is selected rather than over it, so
    // what is there now is what the drag adds to.
    dragBase.current = event.ctrlKey || event.metaKey ? selection : null;
    if (!autoScroll.current) autoScroll.current = requestAnimationFrame(runAutoScroll);
    document.body.style.userSelect = "none";
  };

  /** Dragging across cells selects the block it spans, as Excel's does. */
  useEffect(() => {
    const onMove = (event: PointerEvent) => {
      const anchor = rangeDrag.current;
      if (!anchor) return;
      // Kept whatever the pointer is over: once it leaves the viewport the
      // auto-scroll pass is the only thing that can still act on it.
      dragPointer.current = { x: event.clientX, y: event.clientY };
      const hit = hitAt(event.clientX, event.clientY);
      if (!hit) return;
      const next = dragTo(anchor, hit);
      if (!next) return;
      anchor.dragged = true;
      const base = dragBase.current;
      onSelect(base ? withArea(base, next) : next);
    };
    const onUp = () => {
      // A drag that never armed — the press was consumed by the dropdown arrow,
      // by a grouping button, or by a header resize — set no flag of its own,
      // and its release says nothing about the click that follows it.
      if (rangeDrag.current || dragPointer.current) {
        suppressClick.current = rangeDrag.current?.dragged ?? false;
      }
      rangeDrag.current = null;
      dragBase.current = null;
      dragPointer.current = null;
      cancelAnimationFrame(autoScroll.current);
      autoScroll.current = 0;
      document.body.style.userSelect = "";
    };
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onUp);
    return () => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onUp);
    };
  }, [dragTo, hitAt, onSelect]);

  // --- resize by dragging a gutter boundary ---
  // A sheet switch puts a grip that was being dragged away with the sheet.
  useEffect(() => {
    drag.current = null;
    resizePointer.current = null;
    cancelAnimationFrame(resizeAutoScroll.current);
    resizeAutoScroll.current = 0;
    onResizeGuide?.(null);
  }, [sheetKey, onResizeGuide]);

  /** Whether a line is hidden or filtered out of a cascade drag. */
  const skippedInCascade = useCallback(
    (kind: "col" | "row", index: number, hiddenStart: ReadonlySet<number>) =>
      hiddenStart.has(index) || (kind === "row" && displayOfRow(index) < 0),
    [displayOfRow],
  );

  /** A line's width or height as it stands, in the sheet's own pixels. */
  const lineSize = useCallback(
    (kind: "col" | "row", index: number): number => {
      if (kind === "col") return spanAt(colOffsets, index);
      const display = displayOfRow(index);
      return display < 0 ? 0 : spanAt(rowOffsets, display);
    },
    [colOffsets, rowOffsets, displayOfRow],
  );

  useEffect(() => {
    const apply = (clientX: number, clientY: number) => {
      const active = drag.current;
      if (!active) return;
      // The first move of a grip is the gesture's one undo step; the rest of
      // the drag is the same step's outcome.
      if (!active.recorded) {
        active.recorded = true;
        onEdit?.();
      }
      const el = viewportRef.current;
      const scrolled =
        active.kind === "col"
          ? (el?.scrollLeft ?? active.startScrollLeft) - active.startScrollLeft
          : (el?.scrollTop ?? active.startScrollTop) - active.startScrollTop;
      const moved =
        ((active.kind === "col" ? clientX - active.start : clientY - active.start) + scrolled) /
        zoomRef.current;
      const clamp = (size: number) =>
        active.kind === "col"
          ? Math.max(1, Math.min(MAX_COL_W, Math.round(size)))
          : Math.max(1, Math.round(size));

      /**
       * The state every touched line should be in for this pointer position,
       * worked out from the sizes at the gesture's start rather than from what
       * the last move wrote — so dragging back right or down puts the lines
       * back instead of drifting.
       */
      const desired = new Map<number, LineState>();
      for (const [line, original] of active.originals) {
        desired.set(line, { hidden: active.hiddenStart.has(line), width: original });
      }
      if (active.mode === "reveal") {
        const width =
          active.kind === "col"
            ? Math.max(1, Math.min(MAX_COL_W, Math.round(moved)))
            : Math.max(1, Math.round(moved));
        desired.set(
          active.index,
          moved > 0 ? { hidden: false, width } : { hidden: true, width: 0 },
        );
      } else if (active.mode === "group") {
        const next = active.size + moved;
        if (next <= 0) {
          for (const line of active.group) desired.set(line, { hidden: true, width: 0 });
        } else {
          const width = clamp(next);
          for (const line of active.group) desired.set(line, { hidden: false, width });
        }
      } else if (moved >= 0) {
        desired.set(active.index, { hidden: false, width: clamp(active.size + moved) });
      } else {
        // Dragging past zero hides the grabbed line and carries on into the
        // line before it, hiding each until the drag's distance is used up.
        let remaining = -moved;
        for (let line = active.index; line >= 0 && remaining > 0; line -= 1) {
          if (skippedInCascade(active.kind, line, active.hiddenStart)) continue;
          let original = active.originals.get(line);
          if (original === undefined) {
            original = lineSize(active.kind, line);
            active.originals.set(line, original);
            active.applied.set(line, { hidden: false, width: original });
          }
          if (remaining >= original) {
            desired.set(line, { hidden: true, width: 0 });
            remaining -= original;
            continue;
          }
          desired.set(line, { hidden: false, width: clamp(original - remaining) });
          break;
        }
      }

      if (onResizeGuide) {
        const rect = viewportRef.current?.getBoundingClientRect();
        if (rect) {
          const target = desired.get(active.index);
          const size = target && !target.hidden ? target.width : 0;
          let delta: number;
          if (active.mode === "reveal") {
            delta = target && !target.hidden ? target.width : 0;
          } else if (!target || target.hidden) {
            delta = active.mode === "group" ? Math.min(0, moved) : moved;
          } else {
            delta = target.width - active.size;
          }
          const at = active.edge + delta * zoomRef.current;
          onResizeGuide({
            kind: active.kind,
            size,
            left: rect.left,
            top: rect.top,
            right: rect.right,
            bottom: rect.bottom,
            at: Math.round(
              active.kind === "col"
                ? Math.max(rect.left, Math.min(rect.right, at))
                : Math.max(rect.top, Math.min(rect.bottom, at)),
            ),
            x: Math.round(clientX + 12),
            y: Math.round(clientY + 12),
          });
        }
      }

      for (const [line, want] of desired) {
        let current = active.applied.get(line);
        if (!current) {
          current = {
            hidden: active.hiddenStart.has(line),
            width: active.originals.get(line) ?? 0,
          };
          active.applied.set(line, current);
        }
        if (want.hidden !== current.hidden) {
          setLinesHidden(active.kind, [line], want.hidden);
          current.hidden = want.hidden;
        }
        if (!want.hidden && want.width !== current.width) {
          if (active.kind === "col") resizeColumns([line], want.width);
          else resizeRows([line], want.width);
          current.width = want.width;
        }
      }
    };
    // Carries a col or row resize on while the pointer rests at an edge of the
    // sheet area, the way a drag-select does; the scrolled offset counts as
    // pointer movement, so the boundary keeps following the pointer as the
    // view moves under it.
    const tick = () => {
      resizeAutoScroll.current = 0;
      const active = drag.current;
      const point = resizePointer.current;
      const el = viewportRef.current;
      if (!active || !point || !el) return;
      const rect = el.getBoundingClientRect();
      const z = zoomRef.current;
      const left = rect.left + headerW * z;
      const top = rect.top + headerH * z;
      const right = rect.left + el.clientWidth;
      const bottom = rect.top + el.clientHeight;
      const speed = (delta: number) => Math.max(-40, Math.min(40, delta * 0.6));
      const beforeTop = el.scrollTop;
      const beforeLeft = el.scrollLeft;
      if (active.kind === "col") {
        if (point.x < left) el.scrollLeft += speed(point.x - left);
        else if (point.x > right) el.scrollLeft += speed(point.x - right);
      } else if (point.y < top) {
        el.scrollTop += speed(point.y - top);
      } else if (point.y > bottom) {
        el.scrollTop += speed(point.y - bottom);
      }
      if (el.scrollTop !== beforeTop || el.scrollLeft !== beforeLeft) {
        scrollRef.current = { top: el.scrollTop / z, left: el.scrollLeft / z };
        schedule("both");
        apply(point.x, point.y);
      }
      resizeAutoScroll.current = requestAnimationFrame(tick);
    };
    const onMove = (event: PointerEvent) => {
      if (!drag.current) return;
      resizePointer.current = { x: event.clientX, y: event.clientY };
      if (!resizeAutoScroll.current) resizeAutoScroll.current = requestAnimationFrame(tick);
      apply(event.clientX, event.clientY);
    };
    const onUp = () => {
      const active = drag.current;
      if (!active) return;
      // A resize that moved is a drag, not a click on whatever it was let go
      // over — the viewport scrolls under the pointer while it is held at an
      // edge, so the release can land on a header or the corner.
      if (active.recorded) suppressClick.current = true;
      drag.current = null;
      resizePointer.current = null;
      cancelAnimationFrame(resizeAutoScroll.current);
      resizeAutoScroll.current = 0;
      onResizeGuide?.(null);
    };
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onUp);
    // Resizing a line reruns this effect as the metrics change under the drag;
    // the frame that was carrying it is cancelled above and picked up again.
    if (drag.current && resizePointer.current && !resizeAutoScroll.current) {
      resizeAutoScroll.current = requestAnimationFrame(tick);
    }
    return () => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onUp);
      cancelAnimationFrame(resizeAutoScroll.current);
      resizeAutoScroll.current = 0;
    };
  }, [
    headerH,
    headerW,
    lineSize,
    onEdit,
    onResizeGuide,
    resizeColumns,
    resizeRows,
    schedule,
    scrollRef,
    setLinesHidden,
    skippedInCascade,
    viewportRef,
    zoomRef,
  ]);

  /** The boundary a pointer is within grabbing distance of, or null. */
  const resizeTargetAt = useCallback(
    (clientX: number, clientY: number): { kind: "col" | "row"; index: number } | null => {
      const el = viewportRef.current;
      if (!el) return null;
      const rect = el.getBoundingClientRect();
      const z = zoomRef.current;
      const px = clientX - rect.left;
      const py = clientY - rect.top;
      // The grab distance is in screen pixels, the offsets are in the sheet's.
      const grab = RESIZE_HANDLE / 2 / z;

      if (py < headerH * z && px >= headerW * z) {
        const x = (px + el.scrollLeft) / z - headerW;
        // The boundary under the pointer is the trailing edge of the column it
        // is in, or the leading edge of that column — which is the previous
        // column's trailing one. Two comparisons, not a scan of every column.
        const col = Math.min(sheetColCount - 1, indexAt(colOffsets, x));
        if (Math.abs(colOffsets[col + 1] - x) <= grab) return { kind: "col", index: col };
        if (col > 0 && Math.abs(colOffsets[col] - x) <= grab)
          return { kind: "col", index: col - 1 };
        return null;
      }
      if (px < headerW * z && py >= headerH * z) {
        const y = (py + el.scrollTop) / z - headerH;
        const display = Math.min(displayRowCount - 1, indexAt(rowOffsets, y));
        const rowAt = (index: number) => (index < 0 ? -1 : sheetRowOf(index));
        if (Math.abs(rowOffsets[display + 1] - y) <= grab) {
          const row = rowAt(display);
          if (row >= 0) return { kind: "row", index: row };
        }
        if (display > 0 && Math.abs(rowOffsets[display] - y) <= grab) {
          const row = rowAt(display - 1);
          if (row >= 0) return { kind: "row", index: row };
        }
        return null;
      }
      return null;
    },
    [
      colOffsets,
      rowOffsets,
      sheetColCount,
      sheetRowOf,
      displayRowCount,
      headerW,
      headerH,
      viewportRef,
      zoomRef,
    ],
  );

  /**
   * Which rows a grip on one of them acts on. A run the selection already
   * covers is resized whole — dragging one of its row heights is how Excel
   * gives several rows the same height — and a row outside it stands alone.
   */
  const rowsForResize = (row: number): number[] => {
    const covers =
      selection.kind === "row" && row >= selection.row && row < selection.row + selection.rows;
    if (!covers) return [row];
    return Array.from({ length: selection.rows }, (_, offset) => selection.row + offset);
  };

  /**
   * Which columns a grip on one of them acts on. A run the selection already
   * covers is resized whole, as rows are — the same way Excel treats a
   * selected run of columns — and a column outside it stands alone.
   */
  const colsForResize = (col: number): number[] => {
    const covers =
      selection.kind === "column" && col >= selection.col && col < selection.col + selection.cols;
    if (!covers) return [col];
    return Array.from({ length: selection.cols }, (_, offset) => selection.col + offset);
  };

  const handlePointerDownCapture = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;
    const target = resizeTargetAt(event.clientX, event.clientY);
    if (!target) return;
    event.preventDefault();
    event.stopPropagation();
    const hiddenStart = new Set(target.kind === "col" ? hiddenCols : hiddenRows);
    const hidden = hiddenStart.has(target.index);
    const size = lineSize(target.kind, target.index);
    const group = target.kind === "row" ? rowsForResize(target.index) : colsForResize(target.index);
    const visibleGroup =
      hidden || group.length < 2
        ? []
        : group.filter((line) => !skippedInCascade(target.kind, line, hiddenStart));
    const mode: ResizeDrag["mode"] = hidden
      ? "reveal"
      : visibleGroup.length > 1
        ? "group"
        : "cascade";
    const originals = new Map<number, number>();
    const applied = new Map<number, LineState>();
    const lines = mode === "group" ? visibleGroup : [target.index];
    for (const line of lines) {
      const original = line === target.index ? size : lineSize(target.kind, line);
      originals.set(line, original);
      applied.set(line, { hidden: hiddenStart.has(line), width: original });
    }
    const el = viewportRef.current;
    const rect = el?.getBoundingClientRect();
    const z = zoomRef.current;
    const display = target.kind === "row" ? displayOfRow(target.index) : -1;
    const sheetEdge =
      target.kind === "col"
        ? (colOffsets[target.index + 1] ?? colOffsets[target.index] ?? 0)
        : display >= 0
          ? (rowOffsets[display + 1] ?? rowOffsets[display] ?? 0)
          : 0;
    const edge =
      rect && el
        ? target.kind === "col"
          ? rect.left + (headerW + sheetEdge) * z - el.scrollLeft
          : rect.top + (headerH + sheetEdge) * z - el.scrollTop
        : target.kind === "col"
          ? event.clientX
          : event.clientY;
    drag.current = {
      kind: target.kind,
      index: target.index,
      edge,
      start: target.kind === "col" ? event.clientX : event.clientY,
      size,
      recorded: false,
      mode,
      group: mode === "group" ? visibleGroup : [],
      hiddenStart,
      originals,
      applied,
      startScrollLeft: el?.scrollLeft ?? 0,
      startScrollTop: el?.scrollTop ?? 0,
    };
    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // A synthetic pointer has no active id to capture, which is not an error here.
    }
  };

  const handlePointerMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (drag.current) return;
    const el = viewportRef.current;
    if (!el) return;
    const target = resizeTargetAt(event.clientX, event.clientY);
    const outline = target ? false : outlineAt(event.clientX, event.clientY);
    el.style.cursor = target
      ? target.kind === "col"
        ? "col-resize"
        : "row-resize"
      : outline
        ? "pointer"
        : "";
    updateHover(
      target || outline ? null : hitAt(event.clientX, event.clientY),
      event.clientX,
      event.clientY,
    );
  };

  const handlePointerLeave = () => {
    clearHover();
  };

  return {
    handleClick,
    handleDoubleClick,
    handleContextMenu,
    handlePointerDown,
    handlePointerDownCapture,
    handlePointerMove,
    handlePointerLeave,
  };
}
