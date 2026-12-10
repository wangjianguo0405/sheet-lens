import type { RefObject } from "react";

import { canvasTheme, type CanvasTheme } from "@/lib/render/canvasTheme";
import {
  sheetIdentity,
  type AutoFilter,
  type Cell,
  type CellPos,
  type CellStyle,
  type DataBarCell,
  type DataValidation,
  type IconCell,
  type MergeRect,
  type RichRun,
  type SheetInfo,
  type SheetLayout,
} from "@/lib/data/excel";
import { textRuns, type TextColors } from "@/lib/model/formats";
import type { Point, ScrollPos, Size } from "@/lib/core/geometry";
import {
  OVERSCAN_COLS,
  OVERSCAN_ROWS,
  cellKey,
  indexAt,
  type Metrics,
} from "@/lib/core/gridMetrics";
import { SPLIT_BAR_SPACE, splitPanes, type PaneView, type SplitBands } from "@/lib/core/gridSplit";
import { markKey, type Marks } from "@/lib/model/marks";
import type { LineOutline } from "@/lib/model/outline";
import type { Pagination } from "@/lib/model/pagination";
import type { CopySource, Selection } from "@/lib/model/selection";

/**
 * What the paint pass needs to turn the sheet's state into one frame's view.
 *
 * Everything here is a value the frame reads — the layout, the metrics, the
 * cell lookups — plus the handful of refs whose positions are only known at
 * paint time (the scroll, the client box, the zoom, the selection, the copy
 * marquee). Keeping the refs in the input is what lets the view be built
 * without a React render: a scroll is a ref write, not a state change.
 */
/** Which canvases a paint pass draws. */
export type PaintLayers = "both" | "overlay";

export interface GridView {
  // --- geometry, all in the sheet's own pixels ---
  cols: Metrics;
  rows: Metrics;
  sheetRows: number;
  sheetCols: number;
  /**
   * The rows and columns the sheet hides. Excel draws none of them and skips
   * the number, so the gap is the only sign it gives; a row that is hidden
   * takes no room at all, which is what puts the next one where Excel has it.
   */
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
  /**
   * The header bands: the row numbers and column letters plus any outline
   * gutter on their far side. Excel widens the header when a sheet groups, so
   * these are not the fixed constants.
   */
  headerW: number;
  headerH: number;
  /** The number band alone; `headerW` also carries the outline gutter. */
  rowHeaderW: number;
  /** The sheet's outline groups, or null where it groups nothing. */
  outlineRows: LineOutline | null;
  outlineCols: LineOutline | null;
  /** The overscanned window: display rows, and sheet columns. */
  rowStart: number;
  rowEnd: number;
  colStart: number;
  colEnd: number;
  /** The client box in CSS pixels — the canvas's own size. */
  width: number;
  height: number;
  zoom: number;
  /** Scroll offset in the sheet's own pixels, not zoomed. */
  scrollTop: number;
  scrollLeft: number;

  // --- lookups ---
  sheetRowOf: (display: number) => number;
  displayOfRow: (sheetRow: number) => number;
  cellAt: (row: number, col: number) => Cell | null;
  /**
   * The fetched block holding a cell, or null when it was never read. `cellAt`
   * answers null both for an empty cell and for one whose block is missing,
   * and the text pass has to tell the two apart where it walks left of the
   * window looking for a value that spills into it.
   */
  blockAt: (row: number, col: number) => Cell[][] | null;
  /** Reads the block holding a cell the pass had to look at but was never given. */
  needBlock: (row: number, col: number) => void;
  /**
   * The first column this pane may take a neighbour's overflow from. Frozen
   * columns are a pane of their own, and a value there is clipped at the
   * freeze line rather than drained across the scrolling area.
   */
  leftBound?: number;
  styleAt: (row: number, col: number) => CellStyle | null;
  /**
   * How many times `styleAt` was called this pass, and how many of those the
   * pass-scoped memo answered without doing the work. Owned by the view because
   * the memo lives there; read by the readout to say whether resolving styles
   * is what the surface pass is actually spending its time on.
   */
  styleCalls: { resolved: number; memo: number };
  mergeAt: (row: number, col: number) => MergeRect | null;
  /**
   * The review fill a cell carries, or null when it has none. It is the app's
   * own mark rather than the file's, so it wins over the cell's own fill — a
   * mark is only there because the reader put it there.
   */
  markAt: (row: number, col: number) => string | null;
  /**
   * The data-validation rule governing a cell, if any. Only the active cell's
   * is drawn — Excel's in-cell dropdown appears on the cell the cursor is on.
   */
  validationAt: (row: number, col: number) => DataValidation | null;

  // --- sheet facts ---
  workbookFontFamily: string | null;
  workbookFontSizePx: number;
  showGrid: boolean;
  /**
   * Whether the gutter bands — row numbers, column letters and the outline
   * gutter beside them — are drawn. Off is Excel's View > Headings cleared:
   * the cells start at the viewport's top-left corner and `headerW`/`headerH`
   * are both zero.
   */
  showHeadings: boolean;
  /**
   * Whether the row and column of the cursor are washed. On by default, and
   * the reader's switch rather than the file's — see `lib/focusCell.ts`.
   */
  focusCell: boolean;
  /**
   * A cell a jump landed on — a search hit, Go To, the name box — whose row and
   * column are washed whatever `focusCell` says. The cross exists to answer
   * "where did that put me", and a hit that landed without it is the one case
   * it is for. Cleared the moment the cursor is moved by hand, which hands the
   * question back to the switch.
   */
  focusAt: CellPos | null;
  selection: Selection;
  /**
   * What Ctrl+C took on this sheet, or an empty list when the clipboard holds
   * nothing from it. Drawn as a dashed rule, which is the only sign a copy
   * happened at all: Excel's copy shows nothing else. A Ctrl+clicked selection
   * is copied as several blocks, and Excel's marquee rings each of them.
   */
  copied: MergeRect[];
  /** How far the marquee's dashes have crawled, in pixels. */
  ants: number;
  merges: MergeRect[];
  mergeView: {
    shown: MergeRect[];
    covered: Set<number>;
    /** Each covered cell back to the region holding it, for its fill. */
    at: Map<number, MergeRect>;
  };
  centerRuns: {
    shown: (MergeRect & { text: string | null })[];
    covered: Set<number>;
    /** Each covered cell back to the run holding it, for its dropped edges. */
    at: Map<number, MergeRect>;
  };
  autoFilter: AutoFilter | null;
  /**
   * Whether a filter is hiding rows on this sheet. It decides one thing here:
   * the row numbers of the filtered range are drawn in Excel's blue.
   */
  filtering: boolean;
  printArea: MergeRect | null;
  /**
   * Set for a split pane, whose print-area box is drawn here instead of by the
   * single DOM overlay the ordinary view uses — that overlay knows only the
   * scroller's offset, not each pane's.
   */
  canvasPrintArea?: boolean;
  /**
   * Where Page Break Preview's pages fall, and their numbers. Null in the
   * ordinary view and on a sheet with no page to break.
   */
  pageBreaks: Pagination | null;
  /** What a page number says in the reader's language — "第 2 页", "Page 2". */
  pageLabel: (number: number) => string;
  /**
   * The app's own font stack. Page Break Preview's page number is chrome
   * rather than part of the document — Excel draws it in its UI font, not the
   * workbook's — so it must not be set in the sheet's font.
   */
  uiFont: string;
  /** Whether a cell lies outside the print area, and so takes the grey shade. */
  outsidePrint: (row: number, col: number) => boolean;
  /**
   * Cells that draw part of their text in runs of their own, keyed by cell —
   * the text alone cannot identify them, since two cells may spell the same
   * text with different runs. Empty for most files.
   */
  cellRich: Map<number, RichRun[]>;
  /** Data bars by cell, for the bars Excel draws over the fill. Sparse. */
  dataBars: Map<number, DataBarCell>;
  /** Conditional icon marks by cell. Sparse. */
  icons: Map<number, IconCell>;
  /** Cells carrying a note, keyed the same way. Sparse. */
  notes: Set<number>;
  theme: CanvasTheme;
}

/**
 * What one base pass had to put on the canvas, for the hidden readout.
 *
 * The counts say how much of the visible grid was real work rather than cells
 * the pass walked and left untouched, and the two timings split the pass where
 * its cost actually divides.
 */
export interface PaintStats {
  /** Display rows the pass drew, and columns — their product is the cell count. */
  rows: number;
  cols: number;
  /** Merged regions and Center-Across runs drawn as a single box. */
  spans: number;
  /** Cells whose value was non-empty, so had to be measured and drawn. */
  texts: number;
  /** Milliseconds over the surface pass: fills, gridlines, borders. */
  surfaceMs: number;
  /** Rectangles the surface pass filled — a border side is one of these. */
  surfaceFills: number;
  /** Milliseconds over the text pass. */
  textMs: number;
  /** Style lookups that did the work, and those the memo answered. */
  styleResolved: number;
  styleMemoHits: number;
}

export interface GridViewInput {
  layout: SheetLayout | null;
  layoutSheet: string | null;
  frozenRowCount: number;
  frozenColCount: number;
  splitGeometry: Point | null;
  splitBands: SplitBands | null;
  tabsShown: boolean;
  path: string;
  sheet: SheetInfo;
  cols: GridView["cols"];
  rows: GridView["rows"];
  hiddenRows: GridView["hiddenRows"];
  hiddenCols: GridView["hiddenCols"];
  headerW: number;
  headerH: number;
  rowGutter: number;
  outlineRows: GridView["outlineRows"];
  outlineCols: GridView["outlineCols"];
  rowCount: number;
  colCount: number;
  merges: MergeRect[];
  sheetRowOf: GridView["sheetRowOf"];
  displayOfRow: GridView["displayOfRow"];
  cellAt: GridView["cellAt"];
  blockAt: GridView["blockAt"];
  needBlock: GridView["needBlock"];
  styleAt: GridView["styleAt"];
  marks: Marks;
  fontFamily: string | null;
  fontSize: number;
  showGrid: boolean;
  showHeadings: boolean;
  focusCell: boolean;
  autoFilter: GridView["autoFilter"];
  visibleRows: number[] | null;
  filters: Map<number, string[]>;
  customFilterCols: Set<number>;
  printArea: GridView["printArea"];
  pagination: GridView["pageBreaks"];
  pageLabel: (n: number) => string;
  uiFont: string;
  outsidePrint: (row: number, col: number) => boolean;
  focusAt: GridView["focusAt"];
  textColors: TextColors | undefined;
  scrollRef: RefObject<ScrollPos>;
  sizeRef: RefObject<Size>;
  zoomRef: RefObject<number>;
  selectionRef: RefObject<Selection>;
  copiedRef: RefObject<CopySource | null>;
  antsRef: RefObject<number>;
}

/**
 * One frame's view of the open sheet: the overscanned window, the merges and
 * Center-Across runs it touches, the run/bar/icon/note indexes, and everything
 * the painter reads off a cell. Null until the incoming sheet's layout is in,
 * which is what keeps a switch from flashing blank.
 */
export function buildGridView(input: GridViewInput): GridView | null {
  const {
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
  } = input;

  if (!layout || layoutSheet !== sheetIdentity(path, sheet.name)) return null;
  const scroll = scrollRef.current;
  const size = sizeRef.current;
  const z = zoomRef.current;
  if (size.width <= 0 || size.height <= 0) return null;

  const sheetRows = Math.max(sheet.rows, layout.rows);
  const sheetCols = Math.max(sheet.cols, layout.cols);

  const top = Math.max(0, scroll.top - headerH);
  const left = Math.max(0, scroll.left - headerW);
  const width = size.width / z;
  // A split keeps a row free at the foot of the sheet for its two horizontal
  // bars — unless the tabs are on screen, where those bars live in the tab
  // row and the sheet runs to the bottom of the grid.
  const height = size.height / z - (splitGeometry && !tabsShown ? SPLIT_BAR_SPACE : 0);

  /**
   * The split panes, when there are any. Their ranges are added to the
   * merges and Center-Across runs below, and their views handed to the paint
   * pass: four panes can show four different parts of the sheet, and a merge
   * that is only in one of them still has to be drawable.
   */
  const splitLayout = splitGeometry
    ? splitPanes(
        splitGeometry,
        width,
        height,
        splitBands ?? {
          vTop: scroll.top,
          vBottom: scroll.top,
          hLeft: scroll.left,
          hRight: scroll.left,
        },
        headerW,
        headerH,
      )
    : null;
  const paneRange = (pane: PaneView) => {
    const paneTop = Math.max(0, pane.offset.top - headerH);
    const paneLeft = Math.max(0, pane.offset.left - headerW);
    const bodyW = Math.max(0, pane.width - headerW);
    const bodyH = Math.max(0, pane.height - headerH);
    return {
      rowStart: Math.max(0, indexAt(rows.offsets, paneTop) - OVERSCAN_ROWS),
      rowEnd: Math.min(rowCount, indexAt(rows.offsets, paneTop + bodyH) + 1 + OVERSCAN_ROWS),
      colStart: Math.max(0, indexAt(cols.offsets, paneLeft) - OVERSCAN_COLS),
      colEnd: Math.min(colCount, indexAt(cols.offsets, paneLeft + bodyW) + 1 + OVERSCAN_COLS),
    };
  };

  const range = {
    rowStart: Math.max(0, indexAt(rows.offsets, top) - OVERSCAN_ROWS),
    // The window runs over everything the scroller holds, blank area
    // included: its cells are empty and carry no formatting, but the grid
    // goes on being drawn there.
    rowEnd: Math.min(rowCount, indexAt(rows.offsets, top + height) + 1 + OVERSCAN_ROWS),
    colStart: Math.max(0, indexAt(cols.offsets, left) - OVERSCAN_COLS),
    colEnd: Math.min(colCount, indexAt(cols.offsets, left + width) + 1 + OVERSCAN_COLS),
  };

  // Which merged regions and Center-Across runs are on screen — both depend
  // on the range, so they are worked out here rather than in a memo.
  const first = sheetRowOf(range.rowStart);
  const last = sheetRowOf(Math.max(range.rowStart, range.rowEnd - 1));
  const lo = Math.min(first, last);
  const hi = Math.max(first, last);

  /**
   * Style resolution walks the cell's row runs and then its column runs, so
   * asking per cell per frame is linear in the number of runs. This pass asks
   * about each visible cell more than once (once for the runs, once for the
   * paint, once per neighbour its borders resolve against), so the answers are
   * held for the length of the pass.
   *
   * A window array indexed by display position was tried here, on the theory
   * that the hashing was the cost. It measured no faster — the pass is not
   * bound by any one lookup — and the index arithmetic was the only part of
   * this file that ever produced a silent wrong-border bug. The map stays.
   */
  const styleMemo = new Map<number, CellStyle | null>();
  const styleCalls = { resolved: 0, memo: 0 };
  const styleAtFast = (row: number, col: number): CellStyle | null => {
    // Nothing out in the blank area has a style to resolve, and saying so
    // here rather than inside `styleAt` keeps those cells out of the readout's
    // count as well — the number is meant to say what the pass had to look
    // up, and a screenful of empty offsets is not work the file asked for.
    if (row >= sheetRows || col >= sheetCols) return null;
    const key = cellKey(sheetCols, row, col);
    const hit = styleMemo.get(key);
    if (hit !== undefined) {
      styleCalls.memo += 1;
      return hit;
    }
    styleCalls.resolved += 1;
    const value = styleAt(row, col);
    styleMemo.set(key, value);
    return value;
  };

  const shownMerges: MergeRect[] = [];
  const coveredMerges = new Set<number>();
  /** The same regions as `coveredMerges`, so a lookup is not a scan. */
  const mergeIndex = new Map<number, MergeRect>();
  const seenMerges = new Set<number>();
  /**
   * Adds the merges a rectangular window touches. A frozen band is a window
   * of its own — the pinned rows and the pinned columns sit outside the
   * scrolling range, and a region that straddles the freeze line has to be
   * drawable in both panes.
   */
  const addMerges = (rowLo: number, rowHi: number, colLo: number, colHi: number) => {
    for (const merge of merges) {
      const end = merge.row + merge.rows - 1;
      if (end < rowLo || merge.row > rowHi) continue;
      const endCol = merge.col + merge.cols - 1;
      if (endCol < colLo || merge.col > colHi) continue;
      if (displayOfRow(merge.row) < 0) continue;
      const anchor = cellKey(sheetCols, merge.row, merge.col);
      if (!seenMerges.has(anchor)) {
        seenMerges.add(anchor);
        shownMerges.push(merge);
      }
      for (let r = Math.max(merge.row, rowLo); r <= Math.min(end, rowHi); r += 1) {
        for (let c = Math.max(merge.col, colLo); c <= Math.min(endCol, colHi); c += 1) {
          const key = cellKey(sheetCols, r, c);
          coveredMerges.add(key);
          mergeIndex.set(key, merge);
        }
      }
    }
  };
  const frozenSheetRows = splitGeometry ? 0 : Math.min(frozenRowCount, sheetRows);
  const frozenSheetCols = splitGeometry ? 0 : Math.min(frozenColCount, sheetCols);
  addMerges(lo, hi, range.colStart, range.colEnd);
  if (frozenSheetRows > 0) addMerges(0, frozenSheetRows - 1, range.colStart, range.colEnd);
  if (frozenSheetCols > 0) addMerges(lo, hi, 0, frozenSheetCols - 1);
  for (const pane of splitLayout ?? []) {
    const paneWindow = paneRange(pane);
    const paneFirst = sheetRowOf(paneWindow.rowStart);
    const paneLast = sheetRowOf(Math.max(paneWindow.rowStart, paneWindow.rowEnd - 1));
    addMerges(
      Math.min(paneFirst, paneLast),
      Math.max(paneFirst, paneLast),
      paneWindow.colStart,
      paneWindow.colEnd,
    );
  }
  const mergeAtFast = (row: number, col: number): MergeRect | null =>
    mergeIndex.get(cellKey(sheetCols, row, col)) ?? null;

  /**
   * Review marks, keyed off the pass the same way the styles are — a cell's
   * mark is asked about once for its own fill. Most sheets carry none, so the
   * empty map short-circuits before any key is built.
   */
  const markMemo = new Map<number, string | null>();
  const markAtFast = (row: number, col: number): string | null => {
    if (marks.size === 0) return null;
    // The key only identifies a cell *inside* the sheet: out in the blank area
    // a column past the last one shares its number with the next row's first
    // columns, and this pass does paint out there. On a sheet narrower than
    // the window those blank cells are asked about first, so they answered for
    // the row below and the mark went missing on everything but a merge, whose
    // anchor is read before any row is. Nothing out there carries a mark.
    if (row >= sheetRows || col >= sheetCols) return null;
    const key = cellKey(sheetCols, row, col);
    const hit = markMemo.get(key);
    if (hit !== undefined) return hit;
    const value = marks.get(markKey(sheet.name, row, col)) ?? null;
    markMemo.set(key, value);
    return value;
  };

  /**
   * The validation rule over a cell. Rules are few and each names its blocks,
   * so a walk is cheaper than the per-cell index a mark needs — and this is
   * only asked about the active cell.
   */
  const validations = layout.validations ?? [];
  const validationAtFast = (row: number, col: number) => {
    for (const rule of validations) {
      for (const range of rule.ranges) {
        if (
          row >= range.row &&
          row < range.row + range.rows &&
          col >= range.col &&
          col < range.col + range.cols
        ) {
          return rule;
        }
      }
    }
    return null;
  };

  const shownRuns: (MergeRect & { text: string | null })[] = [];
  const coveredRuns = new Set<number>();
  const joinable = (row: number, col: number) =>
    col >= 0 &&
    col < sheetCols &&
    styleAtFast(row, col)?.horizontal === "centerContinuous" &&
    mergeAtFast(row, col) === null;
  const textAt = (row: number, col: number) => cellAt(row, col)?.text ?? "";
  const seenRuns = new Set<number>();
  /** The same windows the merges get: the scrolling one and the pinned bands. */
  const addRuns = (rowFrom: number, rowTo: number, colFrom: number, colTo: number) => {
    for (let row = rowFrom; row <= rowTo; row += 1) {
      if (row < 0 || row >= sheetRows || displayOfRow(row) < 0) continue;
      for (let col = colFrom; col < colTo; col += 1) {
        if (!joinable(row, col)) continue;
        const text = textAt(row, col) || null;
        /**
         * A run is the cell holding the text and the empty cells after it, and
         * it stops at the next cell with a value of its own — which is why two
         * labels side by side stay two runs. Reading it as one unbroken stretch
         * of the same alignment ran `変更項番` across J..L and then on across
         * the `変更者` columns beside it, centring it over all six.
         */
        if (text === null && joinable(row, col - 1)) continue;
        let end = col;
        while (joinable(row, end + 1) && textAt(row, end + 1) === "") end += 1;
        if (end === col) continue;
        const anchor = cellKey(sheetCols, row, col);
        if (!seenRuns.has(anchor)) {
          seenRuns.add(anchor);
          shownRuns.push({ row, col, rows: 1, cols: end - col + 1, text });
        }
        for (let c = col; c <= end; c += 1) coveredRuns.add(cellKey(sheetCols, row, c));
      }
    }
  };
  addRuns(lo, hi, range.colStart, range.colEnd);
  if (frozenSheetRows > 0) addRuns(0, frozenSheetRows - 1, range.colStart, range.colEnd);
  if (frozenSheetCols > 0) addRuns(lo, hi, 0, frozenSheetCols - 1);
  for (const pane of splitLayout ?? []) {
    const paneWindow = paneRange(pane);
    const paneFirst = sheetRowOf(paneWindow.rowStart);
    const paneLast = sheetRowOf(Math.max(paneWindow.rowStart, paneWindow.rowEnd - 1));
    addRuns(
      Math.min(paneFirst, paneLast),
      Math.max(paneFirst, paneLast),
      paneWindow.colStart,
      paneWindow.colEnd,
    );
  }

  /**
   * Each run's cells back to the run, so the painter can drop the borders
   * between them — Excel draws a Center-Across run as one box.
   */
  const runIndex = new Map<number, MergeRect>();
  for (const run of shownRuns) {
    for (let c = run.col; c < run.col + run.cols; c += 1) {
      runIndex.set(cellKey(sheetCols, run.row, c), run);
    }
  }

  /**
   * The runs a cell draws part of its text in, keyed by the cell. Sparse: only
   * cells that format part of their text are in it, and two cells spelling
   * the same text may carry different runs.
   *
   * The reader's own colours are laid over the file's here, so every
   * consumer — the painter, the field over the cell, each split pane — reads
   * one list and none of them has to know both exist.
   */
  const richIndex = new Map<number, RichRun[]>();
  for (const cell of layout.richCells ?? []) {
    richIndex.set(cellKey(sheetCols, cell.row, cell.col), cell.runs);
  }
  if (textColors && textColors.size > 0) {
    const prefix = `${sheet.name}\u0000`;
    for (const [key, ranges] of textColors) {
      // One map for the whole tab, so only this sheet's cells belong here.
      if (!key.startsWith(prefix)) continue;
      const [row, col] = key.slice(prefix.length).split(":").map(Number);
      if (!Number.isFinite(row) || !Number.isFinite(col)) continue;
      const text = cellAt(row, col)?.text ?? "";
      if (text === "") continue;
      const at = cellKey(sheetCols, row, col);
      const merged = textRuns(richIndex.get(at) ?? null, ranges, text);
      if (merged) richIndex.set(at, merged);
    }
  }

  /** The data bars by cell, for the bars drawn over the cell's fill. */
  const barIndex = new Map<number, DataBarCell>();
  for (const bar of layout.dataBars ?? []) {
    barIndex.set(cellKey(sheetCols, bar.row, bar.col), bar);
  }

  /** The conditional icons by cell. */
  const iconIndex = new Map<number, IconCell>();
  for (const icon of layout.icons ?? []) {
    iconIndex.set(cellKey(sheetCols, icon.row, icon.col), icon);
  }

  /** Cells carrying a note, which Excel marks with a red corner triangle. */
  const noteIndex = new Set<number>();
  for (const note of layout.notes ?? []) {
    noteIndex.add(cellKey(sheetCols, note.row, note.col));
  }

  const view: GridView = {
    cols,
    rows,
    sheetRows,
    sheetCols,
    hiddenRows,
    hiddenCols,
    headerW,
    headerH,
    rowHeaderW: showHeadings ? headerW - rowGutter : 0,
    outlineRows,
    outlineCols,
    ...range,
    width,
    height,
    zoom: z,
    scrollTop: scroll.top,
    scrollLeft: scroll.left,
    sheetRowOf,
    displayOfRow,
    cellAt,
    blockAt,
    needBlock,
    styleAt: styleAtFast,
    styleCalls,
    mergeAt: mergeAtFast,
    markAt: markAtFast,
    validationAt: validationAtFast,
    workbookFontFamily: fontFamily,
    workbookFontSizePx: fontSize,
    showGrid,
    showHeadings,
    focusCell,
    focusAt,
    selection: selectionRef.current,
    copied:
      copiedRef.current?.path === path && copiedRef.current?.sheet === sheet.name
        ? copiedRef.current.rects
        : [],
    ants: antsRef.current,
    merges,
    mergeView: { shown: shownMerges, covered: coveredMerges, at: mergeIndex },
    centerRuns: { shown: shownRuns, covered: coveredRuns, at: runIndex },
    autoFilter,
    filtering: (visibleRows !== null && filters.size > 0) || customFilterCols.size > 0,
    printArea,
    pageBreaks: pagination,
    pageLabel,
    uiFont,
    outsidePrint,
    cellRich: richIndex,
    dataBars: barIndex,
    icons: iconIndex,
    notes: noteIndex,
    theme: canvasTheme(),
  };

  return view;
}
