import { useCallback, useMemo, type Dispatch, type RefObject, type SetStateAction } from "react";

import { paintBase, paintOverlay, valueBox } from "@/lib/render/canvasPaint";
import { cellFontStack, fontString, layoutLines } from "@/lib/render/canvasText";
import type { CellPos } from "@/lib/data/excel";
import type { Rect } from "@/lib/core/geometry";
import {
  ACCENT_INK,
  CELL_PAD_LEFT,
  CELL_PAD_RIGHT,
  LINE_HEIGHT,
  OUTSIDE_PRINT,
  PRINT_AREA_INSIDE,
  PRINT_AREA_LINE,
  OVERSCAN_COLS,
  OVERSCAN_ROWS,
  RING_W,
  indexAt,
  spanAt,
} from "@/lib/core/gridMetrics";
import {
  SPLIT_BAR,
  splitPanes,
  type FreezeBands,
  type PaneId,
  type PaneView,
} from "@/lib/core/gridSplit";
import {
  buildGridView,
  type GridView,
  type GridViewInput,
  type PaintLayers,
  type PaintStats,
} from "@/lib/render/gridView";
import { record, type PaintTimings } from "@/lib/render/paintTimings";

/**
 * The DOM layers one paint pass writes into: canvases, overlay strips, pane
 * wrappers.
 */
interface GridLayers {
  baseRef: RefObject<HTMLCanvasElement | null>;
  overlayRef: RefObject<HTMLCanvasElement | null>;
  /** The clipped strip the filter buttons live in. */
  overlayAreaRef: RefObject<HTMLDivElement | null>;
  promptRef: RefObject<HTMLDivElement | null>;
  promptInfoRef: RefObject<CellPos | null>;
  filterSlots: RefObject<Map<number, HTMLDivElement>>;
  editorRef: RefObject<HTMLDivElement | null>;
  editingRef: RefObject<CellPos | null>;
  pageLayerRef: RefObject<HTMLDivElement | null>;
  shapesInnerRef: RefObject<HTMLDivElement | null>;
  paneLayers: RefObject<Map<PaneId, HTMLDivElement>>;
  paneInners: RefObject<Map<PaneId, HTMLDivElement>>;
  markRef: RefObject<HTMLDivElement | null>;
}

/** The hidden readout's counters, and the render that makes them visible. */
export interface PaintReadout {
  perf: RefObject<PaintTimings>;
  readoutOnRef: RefObject<boolean>;
  lastReadoutTick: RefObject<number>;
  setReadoutTick: Dispatch<SetStateAction<number>>;
}

/**
 * Everything one paint pass is built from: the view's inputs (see
 * `buildGridView`), the callbacks it reads, the hidden readout it feeds, and
 * the DOM layers it writes into, one prop per ref so the caller passes its own
 * refs straight through.
 */
export interface UseGridPaintOptions extends GridViewInput {
  /** Asks for the blocks a pane is about to show. */
  ensureBlocks: (view: GridView) => void;
  /** Sheet-space positions of a print area's edges, in sheet pixels. */
  printColX: (col: number) => number;
  printRowY: (row: number) => number;
  /** The frozen bands actually in force. */
  freeze: FreezeBands;
  /** The device pixel ratio the canvas transform applies, read per frame. */
  dprRef: RefObject<number>;
  /** The hidden readout this pass feeds. */
  readout: PaintReadout;
  baseRef: RefObject<HTMLCanvasElement | null>;
  overlayRef: RefObject<HTMLCanvasElement | null>;
  /** The clipped strip the filter buttons live in. */
  overlayAreaRef: RefObject<HTMLDivElement | null>;
  promptRef: RefObject<HTMLDivElement | null>;
  promptInfoRef: RefObject<CellPos | null>;
  filterSlots: RefObject<Map<number, HTMLDivElement>>;
  editorRef: RefObject<HTMLDivElement | null>;
  editingRef: RefObject<CellPos | null>;
  pageLayerRef: RefObject<HTMLDivElement | null>;
  shapesInnerRef: RefObject<HTMLDivElement | null>;
  paneLayers: RefObject<Map<PaneId, HTMLDivElement>>;
  paneInners: RefObject<Map<PaneId, HTMLDivElement>>;
  markRef: RefObject<HTMLDivElement | null>;
}

/**
 * One frame of the sheet: the cells on two canvases, and the DOM that floats
 * over them — filter buttons, the validation prompt, the field over an open
 * cell, the shape layers and the print-area mark, each put where the canvas
 * drew its cell.
 *
 * This is the imperative pass the rest of the grid calls by ref (a scroll is a
 * ref write, not a render), so it reads positions from refs and writes DOM
 * styles directly. What it draws comes from `buildGridView`, which is pure.
 */
export function useGridPaint({
  layout,
  layoutSheet,
  frozenRowCount,
  frozenColCount,
  splitGeometry,
  splitBands,
  tabsShown,
  path,
  sheet,
  cols,
  rows,
  hiddenRows,
  hiddenCols,
  headerW,
  headerH,
  rowGutter,
  outlineRows,
  outlineCols,
  rowCount,
  colCount,
  merges,
  sheetRowOf,
  displayOfRow,
  cellAt,
  blockAt,
  needBlock,
  styleAt,
  marks,
  fontFamily,
  fontSize,
  showGrid,
  showHeadings,
  focusCell,
  autoFilter,
  visibleRows,
  filters,
  customFilterCols,
  printArea,
  pagination,
  pageLabel,
  uiFont,
  outsidePrint,
  focusAt,
  textColors,
  scrollRef,
  sizeRef,
  zoomRef,
  selectionRef,
  copiedRef,
  antsRef,
  baseRef,
  overlayRef,
  overlayAreaRef,
  promptRef,
  promptInfoRef,
  filterSlots,
  editorRef,
  editingRef,
  pageLayerRef,
  shapesInnerRef,
  paneLayers,
  paneInners,
  markRef,
  ensureBlocks,
  printColX,
  printRowY,
  freeze,
  dprRef,
  readout,
}: UseGridPaintOptions) {
  const viewInput = useMemo<GridViewInput>(
    () => ({
      layout,
      layoutSheet,
      frozenRowCount,
      frozenColCount,
      splitGeometry,
      splitBands,
      tabsShown,
      path,
      sheet,
      cols,
      rows,
      hiddenRows,
      hiddenCols,
      headerW,
      headerH,
      rowGutter,
      outlineRows,
      outlineCols,
      rowCount,
      colCount,
      merges,
      sheetRowOf,
      displayOfRow,
      cellAt,
      blockAt,
      needBlock,
      styleAt,
      marks,
      fontFamily,
      fontSize,
      showGrid,
      showHeadings,
      focusCell,
      autoFilter,
      visibleRows,
      filters,
      customFilterCols,
      printArea,
      pagination,
      pageLabel,
      uiFont,
      outsidePrint,
      focusAt,
      textColors,
      scrollRef,
      sizeRef,
      zoomRef,
      selectionRef,
      copiedRef,
      antsRef,
    }),
    [
      layout,
      layoutSheet,
      frozenRowCount,
      frozenColCount,
      splitGeometry,
      splitBands,
      tabsShown,
      path,
      sheet,
      cols,
      rows,
      hiddenRows,
      hiddenCols,
      headerW,
      headerH,
      rowGutter,
      outlineRows,
      outlineCols,
      rowCount,
      colCount,
      merges,
      sheetRowOf,
      displayOfRow,
      cellAt,
      blockAt,
      needBlock,
      styleAt,
      marks,
      fontFamily,
      fontSize,
      showGrid,
      showHeadings,
      focusCell,
      autoFilter,
      visibleRows,
      filters,
      customFilterCols,
      printArea,
      pagination,
      pageLabel,
      uiFont,
      outsidePrint,
      focusAt,
      textColors,
      scrollRef,
      sizeRef,
      zoomRef,
      selectionRef,
      copiedRef,
      antsRef,
    ],
  );

  /**
   * The DOM the paint pass writes into, kept as one group so the pass is about
   * what it draws rather than where each layer happens to live.
   */
  const layers = useMemo<GridLayers>(
    () => ({
      baseRef,
      overlayRef,
      overlayAreaRef,
      promptRef,
      promptInfoRef,
      filterSlots,
      editorRef,
      editingRef,
      pageLayerRef,
      shapesInnerRef,
      paneLayers,
      paneInners,
      markRef,
    }),
    [
      baseRef,
      overlayRef,
      overlayAreaRef,
      promptRef,
      promptInfoRef,
      filterSlots,
      editorRef,
      editingRef,
      pageLayerRef,
      shapesInnerRef,
      paneLayers,
      paneInners,
      markRef,
    ],
  );

  const paint = useCallback(
    (pass: PaintLayers) => {
      const view = buildGridView(viewInput);
      // Nothing drawn until the incoming sheet's layout is in: leaving the last
      // sheet's pixels untouched is what keeps a switch from flashing blank.
      if (!view) return;
      // What the panes and the DOM layers need beyond the view, taken from the
      // data that owns them rather than passed a second time.
      const { rowCount, colCount, splitGeometry, splitBands } = viewInput;
      const { headerW, headerH, rows, cols } = view;
      const {
        baseRef,
        overlayRef,
        overlayAreaRef,
        promptRef,
        promptInfoRef,
        filterSlots,
        editorRef,
        editingRef,
        pageLayerRef,
        shapesInnerRef,
        paneLayers,
        paneInners,
        markRef,
      } = layers;
      const { perf, readoutOnRef, lastReadoutTick, setReadoutTick } = readout;
      /**
       * The panes a frozen view is divided into, each with the region of the
       * canvas it owns. A pane is the same sheet drawn at its own scroll
       * offset: the pinned rows and columns use no offset at all, so they stay
       * put while the rest scrolls, and the clip is what stops the scrolling
       * content from painting over them.
       */
      const gx = headerW;
      const gy = headerH;
      const fr = freeze.rows;
      const fc = freeze.cols;
      const fw = freeze.width;
      const fh = freeze.height;
      const bodyW = Math.max(0, view.width - gx - fw);
      const bodyH = Math.max(0, view.height - gy - fh);
      const frozenRowEnd = Math.min(rowCount, fr + 1 + OVERSCAN_ROWS);
      const frozenColEnd = Math.min(colCount, fc + 1 + OVERSCAN_COLS);
      const panes: {
        view: GridView;
        clips: Rect[];
        /** Where the pane's own origin sits on the canvas. */
        x: number;
        y: number;
      }[] = [];
      /**
       * A split is drawn as four views of the same sheet, each with its own
       * scroll. A pane view's header bands fall outside its clip for every
       * pane but the ones along the top and left, which is exactly where Excel
       * draws them.
       */
      const splitLayout = splitGeometry
        ? splitPanes(
            splitGeometry,
            view.width,
            view.height,
            splitBands ?? {
              vTop: view.scrollTop,
              vBottom: view.scrollTop,
              hLeft: view.scrollLeft,
              hRight: view.scrollLeft,
            },
            headerW,
            headerH,
          )
        : null;
      const paneView = (pane: PaneView): GridView => {
        const paneTop = Math.max(0, pane.offset.top - headerH);
        const paneLeft = Math.max(0, pane.offset.left - headerW);
        const paneBodyW = Math.max(0, pane.width - headerW);
        const paneBodyH = Math.max(0, pane.height - headerH);
        return {
          ...view,
          width: pane.width,
          height: pane.height,
          scrollTop: pane.offset.top,
          scrollLeft: pane.offset.left,
          canvasPrintArea: true,
          rowStart: Math.max(0, indexAt(rows.offsets, paneTop) - OVERSCAN_ROWS),
          rowEnd: Math.min(
            rowCount,
            indexAt(rows.offsets, paneTop + paneBodyH) + 1 + OVERSCAN_ROWS,
          ),
          colStart: Math.max(0, indexAt(cols.offsets, paneLeft) - OVERSCAN_COLS),
          colEnd: Math.min(
            colCount,
            indexAt(cols.offsets, paneLeft + paneBodyW) + 1 + OVERSCAN_COLS,
          ),
        };
      };
      if (splitLayout) {
        for (const pane of splitLayout) {
          panes.push({ view: paneView(pane), clips: [pane.clip], x: pane.x, y: pane.y });
        }
      } else if (fr === 0 && fc === 0) {
        panes.push({ view, clips: [], x: 0, y: 0 });
      } else {
        if (bodyW > 0 || bodyH > 0) {
          panes.push({
            view: { ...view, leftBound: fc },
            clips: [
              { x: gx + fw, y: gy + fh, w: bodyW, h: bodyH },
              { x: 0, y: gy + fh, w: gx, h: bodyH },
              { x: gx + fw, y: 0, w: bodyW, h: gy },
              { x: 0, y: 0, w: gx, h: gy },
            ],
            x: 0,
            y: 0,
          });
        }
        if (fr > 0 && fh > 0) {
          panes.push({
            view: { ...view, scrollTop: 0, rowStart: 0, rowEnd: frozenRowEnd, leftBound: fc },
            clips: [
              { x: gx + fw, y: gy, w: bodyW, h: fh },
              { x: gx + fw, y: 0, w: bodyW, h: gy },
              ...(fc === 0 ? [{ x: 0, y: gy, w: gx, h: fh }] : []),
            ],
            x: 0,
            y: 0,
          });
        }
        if (fc > 0 && fw > 0) {
          panes.push({
            view: { ...view, scrollLeft: 0, colStart: 0, colEnd: frozenColEnd },
            clips: [
              { x: gx, y: gy + fh, w: fw, h: bodyH },
              { x: 0, y: gy + fh, w: gx, h: bodyH },
              ...(fr === 0 ? [{ x: gx, y: 0, w: fw, h: gy }] : []),
            ],
            x: 0,
            y: 0,
          });
        }
        if (fr > 0 && fc > 0 && fh > 0 && fw > 0) {
          panes.push({
            view: {
              ...view,
              scrollTop: 0,
              scrollLeft: 0,
              rowStart: 0,
              rowEnd: frozenRowEnd,
              colStart: 0,
              colEnd: frozenColEnd,
            },
            clips: [
              { x: gx, y: gy, w: fw, h: fh },
              { x: 0, y: gy, w: gx, h: fh },
              { x: gx, y: 0, w: fw, h: gy },
            ],
            x: 0,
            y: 0,
          });
        }
      }
      const clipTo = (ctx: CanvasRenderingContext2D, clips: Rect[]) => {
        if (clips.length === 0) return;
        ctx.beginPath();
        for (const clip of clips) {
          if (clip.w > 0 && clip.h > 0) ctx.rect(clip.x, clip.y, clip.w, clip.h);
        }
        ctx.clip();
      };

      // Whatever this frame is about to show has to have its data asked for.
      // A pane can reach rows the scrolling window does not, which is the whole
      // point of a frozen one, so each asks for its own.
      for (const pane of panes) ensureBlocks(pane.view);
      const startedAt = performance.now();
      const scale = view.zoom * dprRef.current;
      /**
       * Clear the whole backing store first, in device pixels. The panes clear
       * their own rectangles under the zoom transform, which at anything below
       * 100% leaves the right and bottom of the canvas outside that transform —
       * stale pixels from the previous zoom, reading as "the corner zoomed, the
       * rest didn't".
       */
      const clearAll = (ctx: CanvasRenderingContext2D) => {
        ctx.setTransform(1, 0, 0, 1, 0, 0);
        ctx.clearRect(0, 0, ctx.canvas.width, ctx.canvas.height);
        ctx.setTransform(scale, 0, 0, scale, 0, 0);
      };
      if (pass === "both") {
        const ctx = baseRef.current?.getContext("2d");
        if (ctx) {
          clearAll(ctx);
          const stats: PaintStats = {
            rows: 0,
            cols: 0,
            spans: 0,
            texts: 0,
            surfaceMs: 0,
            surfaceFills: 0,
            textMs: 0,
            styleResolved: 0,
            styleMemoHits: 0,
          };
          for (const pane of panes) {
            ctx.save();
            clipTo(ctx, pane.clips);
            ctx.translate(pane.x, pane.y);
            const part = paintBase(ctx, pane.view);
            ctx.restore();
            stats.rows += part.rows;
            stats.cols += part.cols;
            stats.spans += part.spans;
            stats.texts += part.texts;
            stats.surfaceMs += part.surfaceMs;
            stats.surfaceFills += part.surfaceFills;
            stats.textMs += part.textMs;
            stats.styleResolved += part.styleResolved;
            stats.styleMemoHits += part.styleMemoHits;
          }
          // Excel marks a frozen split with a rule darker than a gridline, drawn
          // across the gutters as well and kept when gridlines are turned off.
          // Every pane is clipped to its own region, so this goes in after them.
          ctx.fillStyle = view.theme.freezeLine;
          if (fr > 0 && fh > 0) ctx.fillRect(0, gy + fh, view.width, 1);
          if (fc > 0 && fw > 0) ctx.fillRect(gx + fw, 0, 1, view.height);
          // A split is divided by a grey bar rather than a rule, across the
          // header bands as well. Measured off Excel's own window.
          if (splitGeometry) {
            ctx.fillStyle = "#D3D3D3";
            if (splitGeometry.x > headerW) {
              ctx.fillRect(splitGeometry.x, 0, SPLIT_BAR, view.height);
            }
            if (splitGeometry.y > headerH) {
              ctx.fillRect(0, splitGeometry.y, view.width, SPLIT_BAR);
            }
          }
          perf.current.stats = stats;
          // Only real base passes enter the window: an overlay-only frame runs
          // no base pass, and folding a zero in would drag the median down to a
          // lie about how fast this actually is.
          record(perf.current.base, performance.now() - startedAt);
          record(perf.current.surface, stats.surfaceMs);
          record(perf.current.text, stats.textMs);
          record(perf.current.cells, stats.rows * stats.cols);

          // The readout is rebuilt from these refs, so a render is what makes it
          // show them. Throttled: a render per frame during a scroll would be a
          // performance problem of its own, and this is a dev-only panel.
          if (readoutOnRef.current && performance.now() - lastReadoutTick.current > 250) {
            lastReadoutTick.current = performance.now();
            setReadoutTick((n) => n + 1);
          }
        }
      }
      const overlayStarted = performance.now();
      const ctx = overlayRef.current?.getContext("2d");
      if (ctx) {
        clearAll(ctx);
        for (const pane of panes) {
          ctx.save();
          clipTo(ctx, pane.clips);
          ctx.translate(pane.x, pane.y);
          paintOverlay(ctx, pane.view);
          ctx.restore();
        }
      }
      perf.current.overlayMs = performance.now() - overlayStarted;
      perf.current.layers = pass === "both" ? 2 : 1;

      // The filter buttons are DOM, so they have to be moved by hand: the
      // canvas scrolls under them and a scroll does not re-render React.
      const area = overlayAreaRef.current;
      if (area) {
        const gutterX = headerW * view.zoom;
        const gutterY = headerH * view.zoom;
        area.style.left = `${gutterX}px`;
        area.style.top = `${gutterY}px`;
        // The view is measured in sheet pixels; the layer that carries the
        // buttons is laid out in screen ones.
        area.style.width = `${Math.max(0, view.width * view.zoom - gutterX)}px`;
        area.style.height = `${Math.max(0, view.height * view.zoom - gutterY)}px`;

        const headerDisplay = view.autoFilter ? view.displayOfRow(view.autoFilter.row) : -1;
        const filterHeaderH = headerDisplay >= 0 ? spanAt(view.rows.offsets, headerDisplay) : 0;
        const headerHidden = view.autoFilter !== null && view.hiddenRows.has(view.autoFilter.row);
        for (const [col, slot] of filterSlots.current) {
          // A split gives every pane its own button; this layer knows only
          // where the scroller's pane has put them, so it keeps out of the way.
          if (splitLayout || headerDisplay < 0 || headerHidden || view.hiddenCols.has(col)) {
            slot.style.display = "none";
            continue;
          }
          const x = (view.cols.offsets[col] - (col < fc ? 0 : view.scrollLeft)) * view.zoom;
          const y =
            (view.rows.offsets[headerDisplay] - (headerDisplay < fr ? 0 : view.scrollTop)) *
            view.zoom;
          // A column scrolled under the frozen band belongs to the scrolling
          // pane, which is clipped there; this layer is above the canvas, so
          // its button has to be hidden by hand or it shows over the fixed
          // columns. Same for a header row scrolled under frozen rows.
          const underFreeze =
            (col >= fc && x < freeze.width * view.zoom) ||
            (headerDisplay >= fr && y < freeze.height * view.zoom);
          slot.style.display = underFreeze ? "none" : "";
          if (underFreeze) continue;
          slot.style.transform = `translate(${x}px, ${y}px)`;
          slot.style.width = `${spanAt(view.cols.offsets, col) * view.zoom}px`;
          slot.style.height = `${filterHeaderH * view.zoom}px`;
        }

        // The file's input prompt sits beside the active cell — to its right
        // when that fits, to its left otherwise, and never past the view's own
        // edges, which is where Excel keeps it too.
        const prompt = promptRef.current;
        if (prompt) {
          const info = promptInfoRef.current;
          const display = info ? view.displayOfRow(info.row) : -1;
          if (
            !info ||
            display < 0 ||
            splitLayout ||
            view.hiddenRows.has(info.row) ||
            view.hiddenCols.has(info.col)
          ) {
            prompt.style.display = "none";
          } else {
            const x =
              (view.cols.offsets[info.col] - (info.col < fc ? 0 : view.scrollLeft)) * view.zoom;
            const y =
              (view.rows.offsets[display] - (display < fr ? 0 : view.scrollTop)) * view.zoom;
            const w = spanAt(view.cols.offsets, info.col) * view.zoom;
            prompt.style.display = "";
            prompt.style.transform = "translate(0px, 0px)";
            const pw = prompt.offsetWidth;
            const ph = prompt.offsetHeight;
            const left = x + w + 2 + pw <= area.clientWidth ? x + w + 2 : Math.max(0, x - pw - 2);
            const top = Math.min(Math.max(0, y), Math.max(0, area.clientHeight - ph - 1));
            prompt.style.transform = `translate(${left}px, ${top}px)`;
          }
        }

        // The field over an open cell is DOM as well, and goes where its cell
        // is — over the whole merge when the cell is part of one, in that cell's
        // own font and fill, so what is read there reads as what was on the
        // sheet rather than as a box that appeared over it.
        const field = editorRef.current;
        if (field) {
          const at = editingRef.current;
          const merge = at ? view.mergeAt(at.row, at.col) : null;
          const row = at ? (merge?.row ?? at.row) : -1;
          // Where that row is on screen. The offsets are indexed by the rows
          // this view shows, which a filter has thinned out, so the sheet's own
          // row number would put the field over whatever cell now stands there
          // — a row above the edit having been hidden moves it up.
          const display = row < 0 ? -1 : view.displayOfRow(row);
          const col = at ? (merge?.col ?? at.col) : -1;
          if (!at || display < 0 || view.hiddenRows.has(row) || view.hiddenCols.has(col)) {
            // No cell open, or the cell's row or column is not on screen:
            // either way there is nothing for the field to sit on.
            field.style.display = "none";
          } else {
            const style = view.styleAt(at.row, at.col);
            let w = 0;
            for (let c = col; c < col + (merge?.cols ?? 1); c += 1) {
              w += spanAt(view.cols.offsets, c);
            }
            // A value is read in the room beside a narrow cell when the cells
            // after it are empty, and the field has to be that same box: the
            // width of the column alone is nothing at all for a column two
            // pixels wide. A merge is painted whole and never spills.
            let left = 0;
            // How far a centred value's drawing centre sits from the widened
            // box's own; the field has to wear the same offset as padding.
            let centerShift = 0;
            if (!merge) {
              const spill = valueBox(view, row, col, w, CELL_PAD_LEFT, CELL_PAD_RIGHT);
              left = spill.left;
              w = spill.w;
              centerShift = spill.shift;
            }
            // The merge's own rows, as far down the view as the last of them
            // still shows.
            const lastRow = row + (merge?.rows ?? 1) - 1;
            let lastDisplay = display;
            for (let r = row; r <= lastRow; r += 1) {
              const shown = view.displayOfRow(r);
              if (shown >= 0) lastDisplay = shown;
            }
            let h = 0;
            for (let r = display; r <= lastDisplay; r += 1) {
              h += spanAt(view.rows.offsets, r);
            }
            const size = (style?.sizePx ?? view.workbookFontSizePx) * view.zoom;
            field.style.display = "";
            field.style.transform =
              `translate(${(view.cols.offsets[col] - left - (col < fc ? 0 : view.scrollLeft)) * view.zoom}px, ` +
              `${(view.rows.offsets[display] - (display < fr ? 0 : view.scrollTop)) * view.zoom}px)`;
            // The cell's boundary is one pixel past its last one on the right
            // and bottom — that is where the ring and the cell's own border are
            // drawn. The field has to reach that far, and it wears the
            // selection's own rule rather than a border of its own: an inset
            // shadow takes no room in the box, so the rule lands on the pixels
            // the selection covers while the cell's text stays exactly where the
            // canvas drew it. A border cannot — its width comes out of the
            // content box, which pushed the text along and left a top-aligned
            // cell's line nowhere to go.
            field.style.width = `${(w + 1) * view.zoom}px`;
            field.style.height = `${(h + 1) * view.zoom}px`;
            field.style.boxShadow = `inset 0 0 0 ${RING_W * view.zoom}px ${ACCENT_INK}`;
            // The cell's own insets, scaled with the view: 3 left and 2 right,
            // which is Excel's and is not symmetric. The extra pixel the field
            // is wider by belongs to the right one, so the text ends where the
            // canvas ends it rather than one pixel short. A centred value is
            // still centred on its cell, so the widened field's padding takes
            // twice the shift: padding moves a centred line by half of it.
            field.style.paddingLeft = `${(CELL_PAD_LEFT + 2 * centerShift) * view.zoom}px`;
            field.style.paddingRight = `${(CELL_PAD_RIGHT + 1) * view.zoom}px`;
            field.style.paddingBottom = "0px";
            field.style.font =
              `${style?.italic ? "italic " : ""}${style?.bold ? "700 " : ""}${size}px ` +
              cellFontStack(style?.family ?? null, view.workbookFontFamily);
            field.style.color = style?.color ?? "";
            // What the canvas painted under the text, in the canvas's own
            // order: the reader's mark wins over everything, the print shade
            // sits over the file's fill, and white is only what is left when
            // the file says nothing. The field's own white used to cover
            // whatever was there, so a marked cell lost its colour the moment
            // it was opened.
            field.style.background =
              view.markAt(row, col) ??
              (view.outsidePrint(at.row, at.col) ? OUTSIDE_PRINT : (style?.fill ?? "#fff"));
            field.style.textAlign =
              style?.horizontal === "center" || style?.horizontal === "centerContinuous"
                ? "center"
                : style?.horizontal === "right"
                  ? "right"
                  : "left";
            // Where the cell's own text sat. The canvas places the whole block
            // of lines — a wrapped or multi-line value is centred or bottom-
            // aligned as a block — so the field has to count the same lines.
            // Counting one put a single line's box where the painter put
            // several, and the text spilled out of a field it should have
            // filled, reading as a white gap with a scrollbar in it.
            //
            // `layoutLines` with the painter's own inputs is the answer: the
            // same font, the same width, the same wrap flag. `w` is already
            // the merge's whole width, so a merged cell wraps where it drew.
            const lineHeight = size * LINE_HEIGHT;
            const blockLines = layoutLines(
              fontString(
                cellFontStack(style?.family ?? null, view.workbookFontFamily),
                style?.sizePx ?? view.workbookFontSizePx,
                style?.bold ?? false,
                style?.italic ?? false,
              ),
              view.cellAt(at.row, at.col)?.text ?? "",
              w - CELL_PAD_LEFT - CELL_PAD_RIGHT,
              style?.wrap ?? false,
            ).length;
            const blockHeight = blockLines * lineHeight;
            const room = h * view.zoom - blockHeight;
            const vertical = style?.vertical ?? "bottom";
            field.style.lineHeight = `${lineHeight}px`;
            field.style.paddingTop = `${Math.max(
              0,
              vertical === "top" ? 0 : vertical === "middle" ? room / 2 : room,
            )}px`;
          }
        }
      }

      // The shapes and the print mark are DOM too, and the canvas underneath
      // them does not scroll — so these layers are translated and scaled with
      // the scroll rather than being scrolled, and clipped to the cell area so
      // a shape near row 0 cannot paint over the gutters.
      /**
       * Under a split every pane carries a layer of its own, moved by that
       * pane's scroll and clipped to its own rectangle — which is how Excel
       * draws them: a shape that straddles the split line shows on both sides
       * of it, each half following its pane.
       */
      if (splitLayout) {
        for (const pane of splitLayout) {
          const page = paneLayers.current.get(pane.id);
          const inner = paneInners.current.get(pane.id);
          if (!page || !inner) continue;
          page.style.left = `${pane.clip.x * view.zoom}px`;
          page.style.top = `${pane.clip.y * view.zoom}px`;
          page.style.width = `${Math.max(0, pane.clip.w * view.zoom)}px`;
          page.style.height = `${Math.max(0, pane.clip.h * view.zoom)}px`;
          inner.style.transform =
            `translate(${-pane.offset.left * view.zoom}px, ${-pane.offset.top * view.zoom}px) ` +
            `scale(${view.zoom})`;
        }
      } else {
        const page = pageLayerRef.current;
        if (page) {
          const gutterX = headerW * view.zoom;
          const gutterY = headerH * view.zoom;
          page.style.left = `${gutterX}px`;
          page.style.top = `${gutterY}px`;
          page.style.width = `${Math.max(0, view.width * view.zoom - gutterX)}px`;
          page.style.height = `${Math.max(0, view.height * view.zoom - gutterY)}px`;

          const inner = shapesInnerRef.current;
          if (inner) {
            inner.style.transform =
              `translate(${-view.scrollLeft * view.zoom}px, ${-view.scrollTop * view.zoom}px) ` +
              `scale(${view.zoom})`;
            // A shape anchored in a frozen band is pinned to it: the layer was
            // just moved by the scroll, so those shapes add it back. The layer
            // does not re-render on a scroll, which is why this is done here
            // rather than with a prop.
            if (freeze.rows > 0 || freeze.cols > 0) {
              for (const node of inner.querySelectorAll<SVGGElement>("[data-shape-x]")) {
                const x = Number(node.dataset.shapeX ?? 0);
                const y = Number(node.dataset.shapeY ?? 0);
                const dx = node.hasAttribute("data-pin-x") ? view.scrollLeft : 0;
                const dy = node.hasAttribute("data-pin-y") ? view.scrollTop : 0;
                node.setAttribute("transform", `translate(${x + dx} ${y + dy})`);
              }
            }
          }

          const mark = markRef.current;
          if (mark) {
            const area = view.printArea;
            if (area && !splitGeometry) {
              const x0 = printColX(area.col);
              const y0 = printRowY(area.row);
              mark.style.display = "";
              // The line straddles the boundary: shifted out by its inner share
              // and widened by the whole line, so it lands as Excel measured it —
              // 1 screen pixel inside the print area and 2 outside.
              mark.style.left = `${(x0 - view.scrollLeft) * view.zoom - PRINT_AREA_INSIDE}px`;
              mark.style.top = `${(y0 - view.scrollTop) * view.zoom - PRINT_AREA_INSIDE}px`;
              mark.style.width = `${
                (printColX(area.col + area.cols) - x0) * view.zoom + PRINT_AREA_LINE
              }px`;
              mark.style.height = `${
                (printRowY(area.row + area.rows) - y0) * view.zoom + PRINT_AREA_LINE
              }px`;
            } else {
              mark.style.display = "none";
            }
          }
        }
      }
    },
    [viewInput, ensureBlocks, printColX, printRowY, freeze, dprRef, layers, readout],
  );

  return paint;
}
