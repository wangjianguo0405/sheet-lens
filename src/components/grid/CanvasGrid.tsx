import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
  type ReactNode,
} from "react";
import { createPortal } from "react-dom";

import { ContextMenu, ContextMenuTrigger } from "@/components/ui/context-menu";
import { FilterButton } from "@/components/grid/FilterButton";
import { ShapeLayer, type ShapeDebugFacts } from "@/components/grid/ShapeLayer";
import { debugFactsOf } from "@/components/grid/GridDebugFacts";
import { useGridWheel } from "@/hooks/grid/useGridWheel";
import { useGridKeys } from "@/hooks/grid/useGridKeys";
import { useGridPointer, type ResizeGuide } from "@/hooks/grid/useGridPointer";
import { useGridHover, type GridNoteTip } from "@/hooks/grid/useGridHover";
import { useCellBlocks } from "@/hooks/grid/useCellBlocks";
import { useGridPaint, type GridLayers, type PaintReadout } from "@/hooks/grid/useGridPaint";
import { useGridSizing } from "@/hooks/grid/useGridSizing";
import { useGridClipboard } from "@/hooks/grid/useGridClipboard";
import { useGridScroll } from "@/hooks/grid/useGridScroll";
import { useSheetSession } from "@/hooks/grid/useSheetSession";
import { useGridEditing } from "@/hooks/grid/useGridEditing";
import { useGridFilters } from "@/hooks/grid/useGridFilters";
import { useSplitBars } from "@/hooks/grid/useSplitBars";
import { useSheetLayout } from "@/hooks/grid/useSheetLayout";
import type {
  GridMetrics,
  SelectCommands,
  SheetLookups,
  SheetSessionSetters,
  SplitState,
  ViewportRefs,
} from "@/hooks/grid/gridShared";
import { GridContextMenu } from "@/components/grid/GridContextMenu";
import { CellEditor } from "@/components/grid/CellEditor";
import { NoteTip } from "@/components/grid/NoteTip";
import { ValueList } from "@/components/grid/ValueList";
import { SplitGrips } from "@/components/grid/SplitGrips";
import { describePaint, type PaintTimings } from "@/lib/render/paintTimings";
import { canvasTheme } from "@/lib/render/canvasTheme";
import { useTranslation } from "react-i18next";
import { clearTextCaches } from "@/lib/render/canvasText";
import { copyText } from "@/lib/ui/clipboard";
import type { Point } from "@/lib/core/geometry";
import { shapeDebugEnabled, subscribeShapeDebug } from "@/lib/ui/debugPanels";
import { MAX_ZOOM, MIN_ZOOM } from "@/lib/ui/zoom";
import {
  currentRegion,
  edgeCell,
  sheetIdentity,
  type Cell,
  type CellPos,
  type CellStyle,
  type MergeRect,
  type NoteCell,
  type PageSetup,
  type RichRun,
  type SheetInfo,
  type SheetLayout,
} from "@/lib/data/excel";
import {
  CJK_FALLBACK,
  COL_HEADER_H,
  LINE_HEIGHT,
  MIN_ROW_H,
  PRINT_AREA_INK,
  PRINT_AREA_LINE,
  rowHeaderWidth,
  cellKey,
  digitWidthPx,
  indexAt,
  pxToChars,
  spanAt,
  styleOfColumn,
  styleOfRow,
  hitAt as hitTestAt,
  type Hit,
} from "@/lib/core/gridMetrics";
import {
  SPLIT_BAR_SPACE,
  splitPanes,
  type Freeze,
  type FreezeBands,
  type PaneId,
  type PaneOffset,
  type SplitBands,
} from "@/lib/core/gridSplit";
import type { GridViewInput } from "@/lib/render/gridView";
import type { SheetView, SheetViews, ViewAnchor } from "@/lib/model/sheetView";
import { paginate } from "@/lib/model/pagination";
import {
  activeArea,
  areasOf,
  colsBetween,
  rangeOver,
  rowsBetween,
  selectionAnchor,
  selectionRef as referenceOf,
  spanOfArea,
  visibleOnly,
  type Area,
  type Selection,
} from "@/lib/model/selection";
import type { Marks } from "@/lib/model/marks";
import {
  formatKey,
  textRuns,
  withFormat,
  type ActiveCellStyle,
  type FilterCount,
  type FilterPane,
  type Formats,
  type TextColors,
  type CharRange,
} from "@/lib/model/formats";
import {
  groupOpen,
  groupToggleLines,
  outlineActionAt as outlineHitAt,
  type OutlineAction,
  type SessionOutline,
} from "@/lib/model/outline";

/** Where a pointer landed: a cell, one of the two gutter strips, or a
 *  select-all square where they meet. */
/** The heading a context menu was opened on, or none when it was a cell. */
type MenuTarget = { kind: "row"; index: number } | { kind: "col"; index: number } | null;

/** Excel's input prompt for the active cell, from the file's validation rule. */
interface PromptInfo {
  row: number;
  col: number;
  title: string;
  text: string;
}

interface GridProps {
  path: string;
  sheet: SheetInfo;
  /**
   * Bumped when the workbook has been read again from disk. The path is the
   * same file either way, so this is what tells the grid that what it holds —
   * the layout, and the blocks of cells fetched under this path — is from the
   * workbook as it used to be.
   */
  revision: number;
  selection: Selection;
  /**
   * Where each sheet of each open workbook was left scrolled, keyed by
   * workbook and then by sheet. The app owns it rather than the grid, so that
   * closing a tab forgets its sheets' positions — the same way it forgets
   * their cursors.
   */
  views: SheetViews;
  onSelect: (selection: Selection) => void;
  /**
   * The review marks this workbook carries, keyed by sheet and cell. They are
   * the app's own, so closing the tab is what forgets them.
   */
  marks: Marks;
  /**
   * The font and alignment the reader laid over the file, by sheet and cell.
   * They are the tab's own, so closing it is what forgets them.
   */
  formats?: Formats;
  /**
   * Text the reader coloured by hand, by sheet and cell, as character ranges
   * of the value. Kept apart from `formats` because it is not a style the cell
   * wears whole — it is a stretch of its text — and the painter takes it the
   * same way the file's own runs arrive.
   */
  textColors?: TextColors;
  /**
   * Paints a stretch of the open cell's text. The field exists only while a
   * cell is open and is read-only, so this is what its selection is for: the
   * reader selects some words and the colour lands on those, not the cell.
   */
  onTextColor?: (at: CharRange, color: string | null) => void;
  /**
   * The font colour for the selection as a whole, for when nothing in the open
   * field is singled out. The field's stretch takes precedence.
   */
  onFormatColor?: (color: string | null) => void;
  /**
   * Where to put the function that decides between the two. The app hands a
   * ref down, and the grid fills it so the ribbon — which owns the button but
   * not the field — can call it.
   */
  textColorVia?: { current: ((color: string | null) => void) | null };
  /** Reports the active cell's style, overlays included, for the ribbon. */
  onActiveStyle?: (style: ActiveCellStyle) => void;
  /**
   * Where the reader froze the sheet from the ribbon, which overrules the
   * file's own `<pane>`. Null means the file decides.
   */
  frozen?: Freeze | null;
  /** Reports the frozen bands actually in force, for the ribbon's toggle. */
  onFrozenChange?: (frozen: Freeze) => void;
  /**
   * The reader's filter decision for this sheet: an area added from the
   * ribbon, or a clearing of the file's own. Null means the file decides.
   */
  filterPane?: FilterPane | null;
  /** Reports whether a filter is in force, for the ribbon's toggle. */
  onFilterState?: (active: boolean) => void;
  /**
   * The groups the reader added or took away from the ribbon, laid over the
   * file's own outline. Null means the file's outline stands as it is.
   */
  sessionOutline?: SessionOutline | null;
  /**
   * Where the reader split the window, as a sheet row and column boundary.
   * Null is no split; a zero row or column means only the other axis is split.
   */
  split?: CellPos | null;
  /** Where a split line is being dragged to a new sheet row/column. */
  onSplitChange?: (next: CellPos) => void;
  /** Where a cell's right-click put the mini toolbar, or null when it is away. */
  onMiniToolbar?: (at: Point | null) => void;
  /** Shows the active cell's note, or clears it when null. */
  onPreviewNote?: (note: CellPos | null) => void;
  /** Asks the search panel to look for a value. */
  onSearchValue?: (text: string) => void;
  onDetail?: (cell: Cell | null) => void;
  /** The extent actually on screen, which can exceed calamine's range. */
  onExtent?: (rows: number, cols: number) => void;
  /** The sheet's page setup, for the ribbon's Scale to Fit group. */
  onPageSetup?: (setup: PageSetup | null) => void;
  /**
   * How many rows the sheet's filter is hiding, or null when it is hiding none.
   * The status bar says it, which is where Excel says it too.
   */
  onFiltered?: (filtered: FilterCount | null) => void;
  /** Steps to the sheet `delta` along in the workbook, for Ctrl+PageUp/Down. */
  onSheetStep?: (delta: number) => void;
  /**
   * A session edit is about to change what the sheet keeps — a dragged size,
   * hidden lines, a moved shape. Called before the change, so the caller can
   * take the snapshot its undo step restores.
   */
  onEdit?: () => void;
  /**
   * Bumped when the caller places the cursor somewhere it has to be *seen* — Go
   * To, or a search hit. Arriving on a sheet is not one of those: Excel puts
   * back the view that sheet was left at, off-screen cursor and all, so a jump
   * is the only thing allowed to drag it.
   */
  reveal?: number;
  /**
   * Bumped when the reader asks the view to fit the selection. A token, not a
   * flag: pressing it twice running is the same request twice.
   */
  zoomToSelection?: number;
  /**
   * A note the reader is pointing at somewhere else — the notes sidebar — to be
   * shown in the sheet as if the cell under it were hovered. Null hides it.
   */
  previewNote?: CellPos | null;
  /** View scale as a percentage, the way Excel names it. */
  zoom: number;
  onZoom: (percent: number) => void;
  /**
   * Whether the sheet shows Excel's gridlines and row/column headings. The app
   * holds both switches, because the ribbon's View > Show and Page Layout >
   * Sheet Options groups are the same two; the grid seeds them from the file —
   * or from where the sheet was left — and reports each arrival.
   */
  showGrid: boolean;
  onShowGrid: (on: boolean) => void;
  showHeadings: boolean;
  onShowHeadings: (on: boolean) => void;
  /**
   * Sits between the filter banner and the grid. Excel stacks them filter →
   * formula bar → cells, so the bar cannot live above the whole view.
   */
  bar?: ReactNode;
  /**
   * Hides the scroller's own horizontal scrollbar, for a caller that draws the
   * sheet's scrollbar itself — level with the sheet tabs, where Excel has it.
   * The sheet gets one scrollbar either way, never two.
   */
  hideHScroll?: boolean;
  /**
   * Whether the sheet tab strip is on screen. A split puts its horizontal bars
   * level with the tabs when they are, and keeps them in a row of their own at
   * the foot of the grid when they are not.
   */
  tabsShown?: boolean;
  /**
   * The tab row's free area, to draw the split's horizontal bars in. They are
   * portalled into it so they sit level with the tabs; without one — or with
   * the tabs hidden — the grid draws them itself.
   */
  splitBarHost?: HTMLElement | null;
  /**
   * Where the split line lies, in screen pixels from the grid's left edge. The
   * tab row segments its horizontal bars there, so it has to know.
   */
  onSplitLine?: (x: number | null) => void;
  /**
   * Excel's Page Break Preview rather than its ordinary view. True shades
   * around the print area and boxes it; false leaves the sheet drawn with no
   * page at all, which is where a workbook that never set a print area belongs.
   */
  pageBreak: boolean;
  /**
   * Whether the cursor's row and column are washed, which is what makes a hit
   * jumped to from the search panel findable at a glance. The reader's switch,
   * so it is the same for every sheet and every workbook.
   */
  focusCell: boolean;
  /**
   * The element the sheet scrolls within, handed out so a scrollbar drawn
   * elsewhere is a view of it rather than a second scroller.
   */
  onViewport?: (element: HTMLDivElement | null) => void;
}

/**
 * A canvas-rendered spreadsheet grid.
 *
 * The DOM grid this replaces drew a div per visible cell and relied on React to
 * reconcile them; moving the selection by one cell rebuilt about a thousand
 * elements, which is what made clicking a cell lag. Here the cells are painted,
 * on two stacked canvases:
 *
 *   base    the cells, their text, the gridlines and the gutter bands — repaint
 *           only when the scroll, the zoom, the size or the data changes.
 *   overlay the selection, and the gutter labels — repaint on a selection
 *           change, which is the common interaction, without touching the layer
 *           that holds every string on screen.
 *
 * The scroller stays a real `overflow: auto` box with a spacer inside it, which
 * keeps native scrollbars, native wheel physics and the existing hit-testing
 * arithmetic; only its content is canvas instead of elements.
 */
/**
 * The blank rows and columns the scroller holds past the sheet's own extent.
 *
 * Excel's sheets are 1,048,576 rows by 16,384 columns and its view runs on well
 * past anything the file holds — a grid that stopped dead at the last cell reads
 * as broken beside it, and there is nowhere to put a note beside the data.
 *
 * It is grown as the view reaches the end and given back when the view comes
 * away from it, rather than laid out once at the sheet's real size: a million
 * rows of offsets is 8 MB of `Float64Array` rebuilt on every sheet switch, and
 * there is nothing to see in the empty millionth row. The floor is what makes
 * the first wheel past the data do anything at all on a sheet that fits its
 * window.
 *
 * A top-up adds half of what the view shows and the giving-back leaves a whole
 * screen behind — both measured in the sheet's own row height and column width,
 * since one screen of a narrow-columned sheet is a very different count from one
 * screen of a wide one. `VOID_MIN_ROWS` / `VOID_MIN_COLS` are the floor, there
 * so that a sheet shorter than its window can be scrolled at all.
 */
const VOID_MIN_ROWS = 64;
const VOID_MIN_COLS = 16;

interface TabSplitBarProps {
  band: "hLeft" | "hRight";
  style: React.CSSProperties;
  /** The band's offset, in sheet units. */
  value: number;
  zoom: number;
  /** The sheet's whole width, and the pane's visible width, in screen pixels. */
  reach: number;
  pane: number;
  onScroll: (band: "hLeft" | "hRight", value: number) => void;
}

/**
 * One of a split's horizontal bars, drawn level with the sheet tabs.
 *
 * The tab row is narrower than the pane such a bar drives — the tabs take the
 * rest of it — so this cannot be a 1:1 view of the band the way the bars inside
 * the grid are. Its content is scaled instead, which keeps the thumb the same
 * share of the sheet that the engine's own bar draws: what is on screen, in the
 * shorter strip.
 */
function TabSplitBar({ band, style, value, zoom, reach, pane, onScroll }: TabSplitBarProps) {
  const ref = useRef<HTMLDivElement>(null);
  /** The position this bar was last put at from its band: its event is an echo. */
  const echoed = useRef(-1);
  /** The empty content's width, and the bar's own, in pixels. */
  const [metrics, setMetrics] = useState({ content: 0, client: 0 });

  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const measure = () => {
      const client = el.clientWidth;
      const content = Math.max(client, Math.round((client * reach) / Math.max(1, pane)));
      setMetrics((prev) =>
        prev.content === content && prev.client === client ? prev : { content, client },
      );
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    return () => observer.disconnect();
  }, [reach, pane]);

  const barRange = Math.max(0, metrics.content - metrics.client);
  const bandRange = Math.max(0, reach - pane);

  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const want = bandRange > 0 ? ((value * zoom) / 100 / bandRange) * barRange : 0;
    if (Math.abs(el.scrollLeft - want) > 1) {
      el.scrollLeft = want;
      // What the engine took, not what was asked for, so a clamp is still
      // recognised as our own write.
      echoed.current = el.scrollLeft;
    }
  }, [value, zoom, barRange, bandRange]);

  return (
    <div
      ref={ref}
      onScroll={() => {
        const el = ref.current;
        if (!el) return;
        if (Math.abs(el.scrollLeft - echoed.current) <= 1) return;
        if (barRange <= 0 || bandRange <= 0) return;
        onScroll(band, ((el.scrollLeft / barRange) * bandRange) / (zoom / 100));
      }}
      className="absolute overflow-x-auto overflow-y-hidden"
      style={style}
    >
      <div style={{ width: metrics.content, height: 1 }} />
    </div>
  );
}

/** Whether a selection still has its anchor on the cell the cross was set to. */
function sameCursor(at: CellPos, selection: Selection): boolean {
  const anchor = selectionAnchor(selection);
  return anchor.row === at.row && anchor.col === at.col;
}

export function CanvasGrid({
  path,
  sheet,
  revision,
  selection,
  views,
  onSelect,
  marks,
  formats,
  textColors,
  onTextColor,
  onFormatColor,
  textColorVia,
  onActiveStyle,
  frozen,
  onFrozenChange,
  filterPane,
  onFilterState,
  sessionOutline,
  split,
  onSplitChange,
  onMiniToolbar,
  onPreviewNote,
  onSearchValue,
  onDetail,
  onExtent,
  onPageSetup,
  onFiltered,
  onSheetStep,
  onEdit,
  reveal,
  zoomToSelection,
  previewNote,
  zoom,
  onZoom,
  showGrid,
  onShowGrid,
  showHeadings,
  onShowHeadings,
  bar,
  hideHScroll,
  tabsShown = false,
  splitBarHost = null,
  onSplitLine,
  pageBreak,
  focusCell,
  onViewport,
}: GridProps) {
  const viewportRef = useRef<HTMLDivElement>(null);
  /** The pane a pointer is over, for the native wheel listener defined early. */
  const paneAtRef = useRef<(x: number, y: number) => PaneId>(() => "br");
  /**
   * How tall the scroller's own horizontal scrollbar is, and 0 when that bar is
   * wanted. A bar cannot be hidden one axis at a time — `overflow-x: hidden`
   * would stop the wheel scrolling the sheet sideways, and a 0-height
   * `::-webkit-scrollbar` takes the vertical bar with it — so when the caller
   * draws the sheet's scrollbar itself, the scroller is made exactly that much
   * taller than the box that clips it and its own bar falls outside. Nothing
   * else about the element changes: same scrolling, same measurements.
   */
  const [hBarHeight, setHBarHeight] = useState(0);
  const baseRef = useRef<HTMLCanvasElement>(null);
  const overlayRef = useRef<HTMLCanvasElement>(null);
  /** The clipped strip the filter buttons live in, over the cell area. */
  const overlayAreaRef = useRef<HTMLDivElement>(null);
  /** The data-validation input prompt, when the active cell carries one. */
  const promptRef = useRef<HTMLDivElement>(null);
  const promptInfoRef = useRef<PromptInfo | null>(null);
  /** One positioned wrapper per filter-header column, keyed by column index. */
  const filterSlots = useRef(new Map<number, HTMLDivElement>());
  /** The clipped cell area the shapes and the print mark live in. */
  const pageLayerRef = useRef<HTMLDivElement>(null);
  const shapesInnerRef = useRef<HTMLDivElement>(null);
  /**
   * The same layers under a split: one per pane, because each pane is its own
   * view of the sheet. A shape is drawn in every pane and moved by that pane's
   * own scroll — Excel splits a shape that straddles the line across both.
   */
  const paneLayers = useRef(new Map<PaneId, HTMLDivElement>());
  const paneInners = useRef(new Map<PaneId, HTMLDivElement>());
  const markRef = useRef<HTMLDivElement>(null);
  /**
   * How long the last frame took, per layer, for the hidden readout. A
   * synthetic sheet cannot reproduce what a real design document costs, so
   * these numbers have to come from the app itself.
   */
  const perf = useRef<PaintTimings>({
    overlayMs: 0,
    layers: 0,
    stats: null,
    base: [],
    surface: [],
    text: [],
    cells: [],
  });

  // A window holding two sheets would describe neither, so a switch starts over
  // and the readout says so until the first pass lands.
  useEffect(() => {
    perf.current.base.length = 0;
    perf.current.surface.length = 0;
    perf.current.text.length = 0;
    perf.current.cells.length = 0;
  }, [path, sheet.name]);

  /**
   * Bumped to make the readout recompute, so it tracks a scroll instead of
   * waiting for the next selection change. The ref mirrors `readoutOn` because
   * that flag is read far below this point.
   */
  const [readoutTick, setReadoutTick] = useState(0);
  const lastReadoutTick = useRef(0);
  const readoutOnRef = useRef(false);

  /**
   * A sheet change hands the keyboard to the grid.
   *
   * Switching sheets — or opening a workbook, which amounts to the same — left
   * focus on whatever had been clicked, so PageUp, Home and the rest did
   * nothing until the grid was clicked first. `preventScroll`, because focusing
   * something that fills the view can otherwise jog the scroller.
   *
   * A field being typed in keeps it, though, and so does anything inside the
   * search panel: a jump to a hit on another sheet is a sheet change like any
   * other, and taking the keyboard off the results would end the walk on the
   * first hit that happened to be on another sheet — the next press of the key
   * would go to the sheet instead, and move the cell rather than the walk. The
   * whole panel is meant, not just its box: the list is walked from wherever in
   * it the focus happens to be, which after a click on a hit is that hit.
   */
  useEffect(() => {
    const active = document.activeElement;
    if (
      active instanceof HTMLElement &&
      active.closest("input, textarea, [contenteditable], [data-search-panel]")
    ) {
      return;
    }
    viewportRef.current?.focus({ preventScroll: true });
    window.getSelection()?.removeAllRanges();
  }, [path, sheet.name]);

  const seeded = useRef<string | null>(null);
  /** Read inside the paint pass, which runs outside React's render. */
  const selectionRef = useRef(selection);
  selectionRef.current = selection;
  const zoomRef = useRef(zoom / 100);
  zoomRef.current = zoom / 100;
  const scrollRef = useRef<SheetView>({ top: 0, left: 0 });
  /**
   * The cursor the view has already been moved to.
   *
   * The pass follows a cursor the user moved — an arrow key, a search hit, Go To
   * — and nothing else. A sheet arriving is not that: its view was just put back
   * where it was left, and the cursor it carries is the one from last time,
   * which is off screen only because it was scrolled out of the way. Excel keeps
   * that state rather than undoing it, so arriving must not count as a move.
   * The cursor is recorded when the sheet changes, since the pass itself runs
   * again for everything that lands with the arrival — the layout, the column
   * metrics — and every one of those runs has to leave the view alone.
   */
  const followedRef = useRef<Selection | null>(null);
  /** The last jump token the pass acted on, so only a new one may drag the view. */
  const revealRef = useRef(reveal ?? 0);
  /**
   * The cell the last jump landed on, its row and column washed whatever the
   * ribbon's switch says. A jump is the one time the reader did not choose
   * where to look — a search hit, Go To, the name box — so the cross answers
   * "where did that put me" even on a sheet read with the switch off.
   *
   * Cleared by any cursor move that is not a jump: the question has been
   * answered and the reader is looking somewhere they meant to.
   */
  const [focusAt, setFocusAt] = useState<CellPos | null>(null);
  /** The jump token the effect below last set the cross from. */
  const localReveal = useRef(reveal ?? 0);
  const sizeRef = useRef({ width: 0, height: 0 });
  /** The same box as state, for the split's scrollbars to lay themselves out. */
  const [box, setBox] = useState({ width: 0, height: 0 });
  const dprRef = useRef(1);

  const [baseColW, setBaseColW] = useState(96);
  const [baseRowH, setBaseRowH] = useState(24);
  const [colOverrides, setColOverrides] = useState<Map<number, number>>(() => new Map());
  const [rowOverrides, setRowOverrides] = useState<Map<number, number>>(() => new Map());
  /**
   * The rows and columns whose size the reader changed here, by hand or by
   * fitting. Only these belong to the session; the rest of the overrides is
   * where the file put them, and a file read again says where they go now.
   */
  const touchedCols = useRef(new Set<number>());
  const touchedRows = useRef(new Set<number>());
  /**
   * Heights worked out from the text, for the rows the file gives none. Excel
   * does the same when it opens a sheet: a row it did not store a height for
   * is fitted to what is in it, which is how a cell of wrapped text gets a row
   * tall enough to show all of it. Kept apart from `rowOverrides` so that what
   * a reader dragged stays a choice of theirs and these follow the content.
   */
  const [autoRowH, setAutoRowH] = useState<Map<number, number>>(() => new Map());
  const [layout, setLayout] = useState<SheetLayout | null>(null);
  /** The split's row and column band positions. */
  const [splitBands, setSplitBands] = useState<SplitBands | null>(null);
  /** The bands as they are now, for the effect that puts the view back unsplit. */
  const splitBandsRef = useRef<SplitBands | null>(null);
  splitBandsRef.current = splitBands;
  /** The pane the keyboard and the next reveal act on. */
  const [splitFocus, setSplitFocus] = useState<PaneId>("br");
  /** The sheet whose split bands have been seeded; geometry changes do not reseed. */
  const splitBandsFor = useRef<string | null>(null);
  /** The sheet whose saved file split has been restored, and its first view. */
  const fileSplitApplied = useRef<string | null>(null);
  const fileSplitSeed = useRef<{ topLeft: [number, number] | null } | null>(null);
  /** Whether the split on screen is the file's own, whose bands start at zero. */
  const fileSplitActive = useRef(false);
  /** Which workbook's sheet the layout in state belongs to — see `sheetIdentity`. */
  const [layoutSheet, setLayoutSheet] = useState<string | null>(null);
  const [fontFamily, setFontFamily] = useState<string | null>(null);
  const [fontSize, setFontSize] = useState(12);
  const [filters, setFilters] = useState<Map<number, string[]>>(() => new Map());
  const [visibleRows, setVisibleRows] = useState<number[] | null>(null);
  /**
   * How much blank area the scroller holds past the sheet's own extent, in rows
   * and columns — as much of Excel's own empty thousands as the view is about
   * to want, grown as it goes and given back when it comes away.
   */
  const [voidRows, setVoidRows] = useState(VOID_MIN_ROWS);
  const [voidCols, setVoidCols] = useState(VOID_MIN_COLS);
  /** The hover readout, and the cell it belongs to so a move within it is free. */
  const [tip, setTip] = useState<({ text: string } & Point) | null>(null);
  /** The rule and width readout shown while a column or row border is dragged. */
  const [resizeGuide, setResizeGuide] = useState<ResizeGuide | null>(null);
  /**
   * The note under the pointer, in screen coordinates, placed beside its cell
   * as Excel shows it. `noteTipRef` mirrors it so the pointer can be tested
   * against the open box without a re-render.
   */
  const [noteTip, setNoteTip] = useState<GridNoteTip | null>(null);
  const noteTipRef = useRef<typeof noteTip>(null);
  const showNote = (value: typeof noteTip) => {
    noteTipRef.current = value;
    setNoteTip(value);
  };
  const layoutReady = layout !== null && layoutSheet === sheetIdentity(path, sheet.name);

  /**
   * Ctrl+A, in Excel's two stages: the cell's current region, then the whole
   * sheet.
   *
   * The region is what the first press has to mean — not the sheet's used
   * extent, which is what it was, and which is the whole sheet whenever the
   * document fills it. The two are indistinguishable on a sheet that is one
   * table, which is most of them, but a document with two tables and a blank
   * row between can tell them apart.
   */
  const selectAll = useCallback(async () => {
    const sheetRows = Math.max(sheet.rows, layout?.rows ?? 0);
    const active = selectionAnchor(selection);
    let region;
    try {
      region = await currentRegion(path, sheet.name, active.row, active.col);
    } catch {
      // The backend is gone; everything is a more honest answer than nothing.
      onSelect(rowsBetween(0, sheetRows - 1));
      return;
    }
    const onRegion =
      selection.kind === "range" &&
      selection.row === region.row &&
      selection.col === region.col &&
      selection.rows === region.rows &&
      selection.cols === region.cols;
    // One cell is what a blank anchor gives — nothing surrounds it, so there is
    // no region to select. Excel falls back to the whole sheet there, and it has
    // to: a block of one cell looks exactly like the cell that was already
    // selected, which would leave the first press appearing to do nothing and
    // the second one doing everything.
    const alone = region.rows === 1 && region.cols === 1;
    onSelect(
      alone || onRegion
        ? rowsBetween(0, sheetRows - 1)
        : rangeOver(region.row, region.col, region.rows, region.cols),
    );
  }, [path, sheet.name, selection, onSelect, sheet.rows, layout]);

  /**
   * Merge rectangles clipped to the cells the parser actually reported. A file
   * can declare regions beyond the used range, and those have no offsets to
   * render at.
   */
  const sheetRowsGuess = Math.max(sheet.rows, layout?.rows ?? 0);
  const sheetColsGuess = Math.max(sheet.cols, layout?.cols ?? 0);

  const { cache, version, cellAt, blockAt, needBlock, ensureBlocks } = useCellBlocks({
    path,
    sheet: sheet.name,
    revision,
    sheetRowCount: sheetRowsGuess,
    sheetColCount: sheetColsGuess,
  });

  /**
   * The filter actually in force. The reader's own decision, when there is
   * one, beats the workbook's: the ribbon can both add a filter the file does
   * not carry and take away one it does.
   */
  const autoFilter = filterPane?.off ? null : (filterPane?.area ?? layout?.autoFilter ?? null);

  /** The frozen bands in force: what the reader set, or what the file says. */
  const frozenRowCount = frozen ? frozen.rows : (layout?.frozenRows ?? 0);
  const frozenColCount = frozen ? frozen.cols : (layout?.frozenCols ?? 0);

  /**
   * Columns the file filters with a condition rather than a value list. Their
   * hidden rows are already the file's own, so only the button's funnel and the
   * blue row numbers depend on this.
   */
  const customFilterCols = useMemo(() => new Set(autoFilter?.custom ?? []), [autoFilter]);
  /** The notes by cell, for the mark's paint and the hover box. */
  const notesByCell = useMemo(() => {
    const map = new Map<number, NoteCell>();
    for (const note of layout?.notes ?? []) {
      map.set(cellKey(sheetColsGuess, note.row, note.col), note);
    }
    return map;
  }, [layout, sheetColsGuess]);

  /**
   * Where shapes have been dragged to, by sheet — session state only. A shape
   * that covers the cells under it can be moved aside, and nothing is written
   * back, so reopening the file puts everything back where it was.
   */
  const [shapeMoves, setShapeMoves] = useState<Map<string, Map<number, Point>>>(() => new Map());
  const shapeMovesKey = `${path}|${sheet.name}`;
  const shapeOffsets = shapeMoves.get(shapeMovesKey);
  const moveShape = useCallback(
    (index: number, x: number, y: number) => {
      // A drag commits once, on release, so this is one undo step.
      onEdit?.();
      setShapeMoves((current) => {
        const next = new Map(current);
        const sheetOffsets = new Map(next.get(shapeMovesKey) ?? []);
        sheetOffsets.set(index, { x, y });
        next.set(shapeMovesKey, sheetOffsets);
        return next;
      });
    },
    [shapeMovesKey, onEdit],
  );

  /**
   * A note's box in sheet pixels. The VML anchors it in cells, so it follows
   * the grid this viewer measured rather than Excel's own column widths.
   */
  const noteBox = (note: NoteCell) => {
    const [c1, dx1, r1, dy1, c2, dx2, r2, dy2] = note.anchor;
    const top = displayOfRow(r1);
    const bottom = displayOfRow(r2);
    if (top < 0 || bottom < 0) return null;
    const x = (cols.offsets[c1] ?? 0) + dx1;
    const y = rows.offsets[top] + dy1;
    const right = (cols.offsets[c2] ?? x) + dx2;
    const bottomY = rows.offsets[bottom] + dy2;
    if (!Number.isFinite(right) || !Number.isFinite(bottomY)) return null;
    if (right <= x || bottomY <= y) return null;
    return { x, y, w: right - x, h: bottomY - y };
  };
  /**
   * The page the shading and the box are drawn around — and nothing at all in
   * the ordinary view, which is the whole of the difference between Excel's two
   * views here. `outsidePrint` below already answers "no" whenever this is null,
   * and the box over the page is the same question asked of the same value.
   */
  const printArea = pageBreak ? (layout?.printArea ?? null) : null;

  /**
   * The columns carrying a filter button. All of them are mounted and moved
   * imperatively rather than being mounted per visible range: a table is a few
   * dozen columns wide at most, and the overlay clips whatever has scrolled
   * out, so tracking the range in React would buy nothing.
   */
  const filterCols = useMemo(() => {
    if (!autoFilter) return [] as number[];
    // A column the file marks `showButton="0"` gets no drop-down: Excel writes
    // that for every column a merged header covers, so a merged title shows a
    // single button at its right edge instead of one on each column.
    const hidden = new Set(autoFilter.hiddenButtons ?? []);
    const out: number[] = [];
    for (let c = autoFilter.col; c < autoFilter.col + autoFilter.cols; c += 1) {
      if (c < sheetColsGuess && !hidden.has(c)) out.push(c);
    }
    return out;
  }, [autoFilter, sheetColsGuess]);

  /**
   * The column whose values a filter button filters.
   *
   * A merged header draws its button at the region's right edge, but the value
   * lives in the region's top-left cell — the rest are empty. So a button on
   * the last column of a merged title reads the first one, which is where
   * Excel reads it too.
   */
  const filterDataCol = useCallback(
    (buttonCol: number): number => {
      if (!layout) return buttonCol;
      for (const merge of layout.merges) {
        if (merge.row > autoFilter!.row || autoFilter!.row >= merge.row + merge.rows) continue;
        if (buttonCol >= merge.col && buttonCol < merge.col + merge.cols) return merge.col;
      }
      return buttonCol;
    },
    [layout, autoFilter],
  );

  const outsidePrint = useCallback(
    (row: number, col: number): boolean => {
      if (!printArea) return false;
      return (
        row < printArea.row ||
        row >= printArea.row + printArea.rows ||
        col < printArea.col ||
        col >= printArea.col + printArea.cols
      );
    },
    [printArea],
  );

  /** The filters as the drop-down list's query takes them. */
  const filterCriteria = useMemo(
    () => [...filters].map(([col, values]) => ({ col, values })),
    [filters],
  );

  const { t } = useTranslation();

  /**
   * What the reader has hidden or shown this session, laid over the file's own
   * answer. Nothing is written back — reopening the workbook shows exactly what
   * Excel shows — so these live and die with the sheet on screen.
   */
  const [hiddenOverride, setHiddenOverride] = useState<{
    rows: Map<number, boolean>;
    cols: Map<number, boolean>;
  }>({ rows: new Map(), cols: new Map() });

  const {
    merges,
    displayRows,
    rowView,
    hiddenRows,
    hiddenCols,
    unshownRows,
    outlineRows,
    outlineCols,
    rowGutter,
    colGutter,
    displayRowCount,
    sheetRowOf,
    displayOfRow,
    rowCount,
    colCount,
    cols,
    rows,
  } = useSheetLayout({
    file: {
      layout,
      sheetRowCount: sheetRowsGuess,
      sheetColCount: sheetColsGuess,
      baseColW,
      baseRowH,
    },
    session: {
      visibleRows,
      autoFilter,
      hiddenOverride,
      sessionOutline,
      colOverrides,
      rowOverrides,
      autoRowH,
    },
    blank: { voidRows, voidCols },
  });

  /**
   * The header the context menu was opened on, when it was one.
   *
   * Kept in a ref beside the state: the state is what the menu draws from, but
   * the action must read the target the pointer chose, not whichever render the
   * item's handler closed over — and a target that outlived its menu sent the
   * next command wherever the last right-click had been.
   */
  const [menuTarget, setMenuTarget] = useState<MenuTarget>(null);
  const menuTargetRef = useRef<MenuTarget>(null);

  const aimMenuAt = (target: MenuTarget) => {
    menuTargetRef.current = target;
    setMenuTarget(target);
  };

  // The number band widens with the digits of the largest row on screen, the
  // way Excel's does; the outline gutter sits beside it, not inside it. With
  // headings off the whole band goes, gutter included — the sheet starts at
  // the viewport's own top-left corner.
  const [rowHeaderW, setRowHeaderW] = useState(() => rowHeaderWidth(1));
  const headerW = showHeadings ? rowHeaderW + rowGutter : 0;
  const headerH = showHeadings ? COL_HEADER_H + colGutter : 0;

  /**
   * Where the split bars sit, in canvas units, and zero for an axis that is
   * not split. A line at the very top or left is no split at all — there is
   * nothing above or left of it to put in a pane.
   */
  const splitGeometry = useMemo(() => {
    if (!split) return null;
    const displayRow = split.row > 0 ? displayOfRow(split.row) : -1;
    // The line is a place on screen, not a place in the sheet: the active
    // cell's offset is measured from the sheet's top, so the view's scroll
    // comes off it. Without this a split made far down the sheet landed below
    // the window and was clamped to its bottom edge.
    const subtractX = fileSplitActive.current ? 0 : scrollRef.current.left;
    const subtractY = fileSplitActive.current ? 0 : scrollRef.current.top;
    const x =
      split.col > 0 && split.col < colCount
        ? headerW + (cols.offsets[split.col] ?? 0) - subtractX
        : 0;
    const y =
      split.row > 0 && displayRow > 0 ? headerH + (rows.offsets[displayRow] ?? 0) - subtractY : 0;
    if (x <= headerW && y <= headerH) return null;
    return { x, y };
  }, [split, displayOfRow, rows, cols, headerW, headerH, colCount]);

  /**
   * The geometry, the viewport and the split, grouped once and handed to every
   * hook that reads them — a group rather than the same numbers each hook
   * would otherwise take separately.
   */
  const metrics: GridMetrics = {
    headerW,
    headerH,
    cols,
    rows,
    displayRowCount,
    displayOfRow,
    sheetRowOf,
  };
  const viewport: ViewportRefs = { viewportRef, zoomRef };
  const splitState: SplitState = { splitGeometry, splitBands, setSplitBands };

  /**
   * The panes the shape layers are laid out in: none when the window is not
   * split, and otherwise one per pane, each with its own scroll. Worked out
   * here rather than in the paint pass because the layers are React elements
   * and there has to be one of them per pane before anything is painted.
   */
  const shapePanes = useMemo(() => {
    if (!splitGeometry || !splitBands || box.width <= 0 || box.height <= 0) return null;
    const z = zoom / 100;
    return splitPanes(
      splitGeometry,
      box.width / z,
      box.height / z - (tabsShown ? 0 : SPLIT_BAR_SPACE),
      splitBands,
      headerW,
      headerH,
    ).filter((pane) => pane.clip.w > 0 && pane.clip.h > 0);
  }, [splitGeometry, splitBands, box, zoom, tabsShown, headerW, headerH]);
  /** How many shape layers there are, which the wheel listener has to follow. */
  const paneCount = shapePanes?.length ?? 0;

  /**
   * Every band starts where the sheet was left, which is what Excel does when
   * the split is made: all four panes show the same cells until one is scrolled.
   */
  useEffect(() => {
    if (!split) {
      /**
       * Leaving the split keeps the view where the reader was looking: the
       * scroller was not the one the panes moved, so it takes the focused
       * pane's position instead of jumping back to where the split began.
       */
      const bands = splitBandsRef.current;
      if (bands) {
        // Excel keeps the top-left pane's view when the split goes (measured:
        // ScrollRow/ScrollColumn are the same before the split and after it is
        // removed), not the focused pane's — which would jump to the cell the
        // split was made at.
        scrollRef.current = { top: bands.vTop, left: bands.hLeft };
        const el = viewportRef.current;
        if (el) {
          el.scrollTop = bands.vTop * zoomRef.current;
          el.scrollLeft = bands.hLeft * zoomRef.current;
        }
      }
      splitBandsFor.current = null;
      fileSplitActive.current = false;
      setSplitBands(null);
      setSplitFocus("br");
      return;
    }
    // Seeded once per sheet. The geometry changes as the blank area grows
    // under a scroll, and reseeding from that reset the panes mid-scroll —
    // which read as the sheet jumping up and down.
    const identity = sheetIdentity(path, sheet.name);
    if (splitBandsFor.current === identity) return;
    splitBandsFor.current = identity;
    // Read the scroller itself, not the remembered position: the bands have to
    // start at the pixels that are on screen or the new bars sit at the far
    // left while the sheet is scrolled somewhere else.
    /**
     * Splitting only adds lines and bars: the scroll is left exactly where it
     * was, so the cells under the reader do not move.
     */
    const el = viewportRef.current;
    const z = zoomRef.current;
    const top = el ? el.scrollTop / z : scrollRef.current.top;
    const left = el ? el.scrollLeft / z : scrollRef.current.left;
    const seed = fileSplitSeed.current;
    if (seed) {
      fileSplitSeed.current = null;
      // The bottom-right pane's first cell is turned into pixels here, against
      // the metrics that are actually in force — precomputing it while the
      // split was being restored could catch a previous layout's row heights.
      let firstTop = 0;
      let firstLeft = 0;
      if (seed.topLeft) {
        const display = displayOfRow(seed.topLeft[0]);
        if (display >= 0) firstTop = rows.offsets[display] ?? 0;
        firstLeft = cols.offsets[seed.topLeft[1]] ?? 0;
      }
      scrollRef.current = { top: firstTop, left: firstLeft };
      setSplitBands({ vTop: 0, vBottom: firstTop, hLeft: 0, hRight: firstLeft });
      const at = selectionAnchor(selection);
      const hasX = split.col > 0;
      const hasY = split.row > 0;
      const bottom = hasY && at.row >= split.row;
      const right = hasX && at.col >= split.col;
      setSplitFocus(
        !hasY
          ? right
            ? "br"
            : "tl"
          : !hasX
            ? bottom
              ? "br"
              : "tl"
            : bottom
              ? right
                ? "br"
                : "bl"
              : right
                ? "tr"
                : "tl",
      );
      return;
    }
    scrollRef.current = { top, left };
    /**
     * The four panes cover the four quadrants around the split, not four copies
     * of the same view: the top-left keeps the scroll it had, the top-right
     * starts at the split column, the bottom-left at the split row, and the
     * bottom-right at both. The cells under the reader therefore do not move —
     * only the two lines appear across them.
     */
    const splitRowDisplay = split.row > 0 ? displayOfRow(split.row) : -1;
    const bottomTop = splitRowDisplay >= 0 ? (rows.offsets[splitRowDisplay] ?? top) : top;
    const rightLeft = split.col > 0 ? (cols.offsets[split.col] ?? left) : left;
    setSplitBands({
      vTop: top,
      vBottom: bottomTop,
      hLeft: left,
      hRight: rightLeft,
    });
    // Excel's active pane after a split is the top-left one (measured), and it
    // is also the view unsplitting returns to.
    setSplitFocus("tl");
    // Deliberately not `selection`, `cols.offsets`/`rows.offsets` or
    // `displayOfRow`: those change on every selection move and on every
    // measured metric, and this effect is what *drops* a split. Re-running it
    // on a selection would collapse the panes the reader just made. The
    // dependency that matters is the split being set or cleared, which is
    // `split` itself — `cols`/`rows` are here only to read their offsets at
    // the moment it happens.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [split, path, sheet.name, cols, rows]);

  /**
   * Restores the file's own View > Split (ECMA-376 §18.3.1.66). The twips are
   * positions in 1/20 pt; only here, where the column widths and font have been
   * measured, can they be turned into a column and row boundary. It is a
   * session view: nothing is ever written back.
   */
  useEffect(() => {
    const saved = layout?.split;
    if (!saved || !layoutSheet) return;
    if (fileSplitApplied.current === layoutSheet) return;
    if (layoutSheet !== sheetIdentity(path, sheet.name)) return;
    fileSplitApplied.current = layoutSheet;

    // 1 point = 4/3 CSS px, and a twip is 1/20 point.
    const toPx = (twips: number) => twips / 15;
    let col = 0;
    let row = 0;
    if (saved.xTwips > 0) {
      col = Math.max(1, Math.min(colCount - 1, indexAt(cols.offsets, toPx(saved.xTwips))));
    }
    if (saved.yTwips > 0) {
      const display = Math.max(
        1,
        Math.min(displayRowCount - 1, indexAt(rows.offsets, toPx(saved.yTwips))),
      );
      row = Math.max(1, sheetRowOf(display));
    }
    if (row === 0 && col === 0) return;

    fileSplitSeed.current = { topLeft: saved.topLeft ?? null };
    fileSplitActive.current = true;
    onSplitChange?.({ row, col });
  }, [
    layout,
    layoutSheet,
    path,
    sheet.name,
    cols,
    rows,
    colCount,
    displayRowCount,
    sheetRowOf,
    displayOfRow,
    onSplitChange,
  ]);

  /**
   * A split at A1 — the view's own top-left corner — has nothing above or to
   * the left of it to put in a pane, and Excel does not make one: it halves the
   * window instead (measured: with A1 selected, `$w.Split = $true` gave
   * SplitRow=15/SplitColumn=13, the middle of what was on screen). The caller
   * reports that case as a split at zero and zero; the row and column under the
   * middle of the view are worked out here, where the metrics are, and handed
   * back once so the split is a real one from then on.
   */
  useEffect(() => {
    if (!split || split.row !== 0 || split.col !== 0) return;
    if (!onSplitChange) return;
    const size = sizeRef.current;
    if (size.width <= 0 || size.height <= 0) return;
    const z = zoomRef.current;
    const y = scrollRef.current.top + size.height / 2 / z - headerH;
    const x = scrollRef.current.left + size.width / 2 / z - headerW;
    const row = Math.max(0, sheetRowOf(Math.max(0, indexAt(rows.offsets, y))));
    const col = Math.max(0, indexAt(cols.offsets, x));
    if (row === 0 && col === 0) return;
    onSplitChange({ row, col });
  }, [split, onSplitChange, rows, cols, headerW, headerH, sheetRowOf]);

  /** A pane's scroll, from the row band and column band it sits in. */
  const bandOffset = useCallback(
    (pane: PaneId): PaneOffset => {
      if (!splitBands) {
        return { top: scrollRef.current.top, left: scrollRef.current.left };
      }
      const bottom = pane === "bl" || pane === "br";
      const right = pane === "tr" || pane === "br";
      return {
        top: bottom ? splitBands.vBottom : splitBands.vTop,
        left: right ? splitBands.hRight : splitBands.hLeft,
      };
    },
    [splitBands],
  );

  const {
    splitBars,
    splitBarRefs,
    scrollSplitBar,
    scrollTabBand,
    tabBarLayout,
    tabBarRightLeft,
    tabBarLeftPane,
    beginSplitDrag,
  } = useSplitBars({
    split: splitState,
    splitCell: split,
    box,
    zoom,
    metrics,
    tabsShown,
    viewport,
    splitBarHost,
    onSplitLine,
    onSplitChange,
    bandOffset,
    colCount,
  });

  /**
   * Keeps the row-number band as wide as the largest row it is showing, which
   * is what Excel does: 28px until row 999, 36 at 1000, 44 at 10000, and so on.
   * Only the digit count matters, so this changes at each power of ten rather
   * than on every scroll.
   */
  const refreshRowHeader = useCallback(() => {
    const node = viewportRef.current;
    const z = zoomRef.current;
    const height = (sizeRef.current?.height || node?.clientHeight || 0) / z;
    const top = Math.max(0, (node ? node.scrollTop / z : scrollRef.current.top) - headerH);
    const last = Math.min(indexAt(rows.offsets, top + height), Math.max(0, rowCount - 1));
    const next = rowHeaderWidth(sheetRowOf(last) + 1);
    setRowHeaderW((current) => (current === next ? current : next));
  }, [headerH, rows, rowCount, sheetRowOf]);

  const minRowH = Math.max(MIN_ROW_H, Math.ceil(fontSize * LINE_HEIGHT));

  /**
   * Where the pages fall, for Page Break Preview.
   *
   * The file stores only the breaks placed by hand; the rest follow from the
   * paper, its margins and the print scale, and are worked out here from the
   * same column widths and row heights the grid paints with — anything else
   * would put a break somewhere the cells are not.
   */
  const pagination = useMemo(() => {
    if (!printArea || !layout?.pageSetup) return null;
    return paginate(layout.pageSetup, printArea, cols, rows, displayOfRow, layout.fontFamily);
  }, [printArea, layout, cols, rows, displayOfRow]);

  /** What Page Break Preview writes in the middle of each page. */
  const pageLabel = useCallback((number: number) => t("print.page", { n: number }), [t]);

  /**
   * The app's own font, for the page number. Excel draws it in the UI font
   * rather than the workbook's — the watermark is part of the view, not of the
   * document, and a sheet set in a Mincho would otherwise print its page
   * number in one too.
   */
  const uiFont = useMemo(
    () =>
      (typeof window === "undefined" ? "" : window.getComputedStyle(document.body).fontFamily) ||
      "sans-serif",
    [],
  );

  /**
   * The frozen bands, in display rows and sheet columns.
   *
   * A frozen row that a filter has taken out of the view holds no height, so
   * the boundary is the first *shown* row at or past the file's count rather
   * than the count itself. The heights and widths come from the same metrics
   * the paint pass lays cells out with, which is what keeps a pinned band and
   * the rows under it from drifting apart.
   */
  const freeze = useMemo<FreezeBands>(() => {
    // A split and a frozen band are two answers to the same question; the
    // split wins for as long as it is on, as it does in Excel.
    const frozenSheetRows = splitGeometry ? 0 : Math.max(0, Math.min(frozenRowCount, rowCount));
    const frozenSheetCols = splitGeometry ? 0 : Math.max(0, Math.min(frozenColCount, colCount));
    let frozenDisplayRows = 0;
    if (frozenSheetRows > 0) {
      if (!rowView) {
        frozenDisplayRows = Math.min(frozenSheetRows, displayRowCount);
      } else {
        let lo = 0;
        let hi = displayRowCount;
        while (lo < hi) {
          const mid = (lo + hi) >> 1;
          if (sheetRowOf(mid) < frozenSheetRows) lo = mid + 1;
          else hi = mid;
        }
        frozenDisplayRows = lo;
      }
    }
    return {
      rows: frozenDisplayRows,
      cols: frozenSheetCols,
      height: frozenDisplayRows > 0 ? (rows.offsets[frozenDisplayRows] ?? 0) : 0,
      width: frozenSheetCols > 0 ? (cols.offsets[frozenSheetCols] ?? 0) : 0,
    };
  }, [
    frozenRowCount,
    frozenColCount,
    splitGeometry,
    rowView,
    rowCount,
    colCount,
    displayRowCount,
    sheetRowOf,
    rows,
    cols,
  ]);

  /**
   * Excel's input prompt: a small yellow note beside the cell the cursor is on,
   * when the file's validation rule asks for one. A range selection shows none
   * — only a single active cell has somewhere to put it.
   */
  const promptInfo = useMemo<PromptInfo | null>(() => {
    if (!layout) return null;
    const at = activeArea(selection);
    if (at.kind !== "cell") return null;
    const rule = (layout.validations ?? []).find(
      (rule) =>
        rule.showInput &&
        (rule.prompt || rule.promptTitle) &&
        rule.ranges.some(
          (range) =>
            at.row >= range.row &&
            at.row < range.row + range.rows &&
            at.col >= range.col &&
            at.col < range.col + range.cols,
        ),
    );
    if (!rule) return null;
    return {
      row: at.row,
      col: at.col,
      title: rule.promptTitle ?? "",
      text: rule.prompt ?? "",
    };
  }, [layout, selection]);
  promptInfoRef.current = promptInfo;

  /**
   * Where the sheet's own extent ends, in sheet pixels.
   *
   * The blank area is a prefix on top of this and never moves it, so this is
   * both the boundary the file's formatting stops at and what the shapes and
   * the print mark are placed against — `cols.total` and `rows.total` now run
   * on past it, and measuring against those put them out in the empty area.
   */
  const usedRowsTotal = rows.offsets[displayRowCount] ?? rows.total;
  const usedColsTotal = cols.offsets[sheetColsGuess] ?? cols.total;

  /**
   * Tops the blank area up when the view has run out of it, and gives back what
   * the view has come away from.
   *
   * The top-up waits until the view actually reaches the end of what is held.
   * Measuring it against the *sheet's* end instead — topping up whenever the
   * view came within a screen of the data — moved the end of the scrollbar
   * along with the thumb for the whole length of the sheet: it grew from the
   * middle outwards and the thumb never approached the right-hand side, which
   * is not how Excel's reads. So the range stands still while there is still
   * somewhere to go, and it moves half a screen at a time — which is also how
   * often either direction costs a state update. A whole screen was tried and
   * read as a lurch: the thumb fell from the far end to two-thirds of the way
   * along every time the area was topped up.
   *
   * The giving-back is the hysteresis: blank is only released once the view has
   * come two screens away from what is held, and then down to one.
   */
  const resizeVoid = useCallback(() => {
    const el = viewportRef.current;
    if (!el) return;
    const z = zoomRef.current;
    const scroll = scrollRef.current;
    const width = el.clientWidth / z;
    const height = el.clientHeight / z;
    // The view's far edges in sheet space, the gutters coming off as they do in
    // `buildView`: both scroll with the content.
    const bottom = Math.max(0, scroll.top - headerH) + height;
    const right = Math.max(0, scroll.left - headerW) + width;

    /**
     * `keep` is the blank held in front of the view once the giving-back has
     * run; a step adds half of what a screen shows, so the blank in front stays
     * under a screen and the thumb never falls far when it is topped up.
     *
     * One call reaches the answer the steps would have reached one commit at a
     * time: a filter can take thousands of rows out of the used range while the
     * view stays parked where the sheet was long, and catching up a half a
     * screen per commit took hundreds of nested updates — past React's limit of
     * fifty, which unmounted the whole window. The steps exist to keep the thumb
     * steady as the reader scrolls to the frontier; the ones that would land
     * between commits are never seen, so they are taken in one jump. While
     * scrolling there is still at most one to take, and the cadence stands.
     */
    const topUp = (
      current: number,
      edge: number,
      used: number,
      size: number,
      keep: number,
      step: number,
    ): number => {
      // A size of zero would leave `edge >= held` true however far this went.
      if (size <= 0) return current;
      let next = current;
      const held = used + next * size;
      if (edge >= held) {
        // The smallest number of steps that brings the held end over the view.
        const steps = Math.ceil((edge - held) / (step * size));
        next += Math.max(1, steps) * step;
      }
      const reached = used + next * size;
      if (reached - edge > 2 * keep * size) {
        next = Math.max(keep, Math.ceil((edge + keep * size - used) / size));
      }
      return next;
    };

    const screenRows = Math.ceil(height / baseRowH);
    const screenCols = Math.ceil(width / baseColW);
    const keepRows = Math.max(VOID_MIN_ROWS, screenRows);
    const keepCols = Math.max(VOID_MIN_COLS, screenCols);
    const stepRows = Math.max(1, Math.ceil(screenRows / 2));
    const stepCols = Math.max(1, Math.ceil(screenCols / 2));

    setVoidRows((current) => topUp(current, bottom, usedRowsTotal, baseRowH, keepRows, stepRows));
    setVoidCols((current) => topUp(current, right, usedColsTotal, baseColW, keepCols, stepCols));
  }, [usedRowsTotal, usedColsTotal, baseRowH, baseColW, headerW, headerH]);
  const resizeVoidRef = useRef(resizeVoid);
  resizeVoidRef.current = resizeVoid;

  /**
   * Where the view was looking, in the sheet's own rows, when a drop-down asked
   * for a new filter.
   *
   * A filter compacts the rows it hides out of the view, so the scroll offset
   * that was the same place on the sheet is no longer: parked at the foot of a
   * long table, applying a filter left the view far past the end of everything,
   * and the blank area — asked to keep a position the rows no longer had — grew
   * half a screen per commit until React stopped it. Excel keeps `ScrollRow`
   * and lets the rows below slide up under it; this records the row at the top
   * of the scrolling pane before the filter lands, and the effect below puts
   * the view back on that row once the new rows are in.
   *
   * Only a filter the drop-down applies records one: a sheet arriving has a
   * saved position of its own to restore, and a filter the ribbon adds hides
   * nothing until a value is picked.
   */
  const pendingAnchor = useRef<ViewAnchor | null>(null);
  /** The row at the top of the scrolling pane — the one below the frozen band. */
  const captureAnchor = useCallback(() => {
    if (displayRowCount <= 0) return null;
    // A row is drawn at `headerH + y - scrollTop`, so the band's lower edge is
    // `scrollTop + freeze.height` in the sheet's own pixels.
    const top = Math.max(0, scrollRef.current.top) + freeze.height;
    const display = Math.min(displayRowCount - 1, Math.max(0, indexAt(rows.offsets, top)));
    return {
      id: sheetIdentity(path, sheet.name),
      row: sheetRowOf(display),
      within: Math.min(Math.max(0, top - rows.offsets[display]), spanAt(rows.offsets, display)),
    };
  }, [displayRowCount, sheetRowOf, rows, freeze, path, sheet.name]);

  useLayoutEffect(() => {
    const anchor = pendingAnchor.current;
    if (!anchor) return;
    pendingAnchor.current = null;
    if (anchor.id !== sheetIdentity(path, sheet.name)) return;
    let at = displayOfRow(anchor.row);
    // The offset into the anchored row only means something while that row is
    // the one on screen. A row the filter hid gives way to the next one shown —
    // which is what Excel shows under a `ScrollRow` that is hidden — and that
    // one starts at its own top.
    let within = anchor.within;
    if (at < 0 && displayRows) {
      let lo = 0;
      let hi = displayRows.length;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (displayRows[mid] < anchor.row) lo = mid + 1;
        else hi = mid;
      }
      at = lo < displayRows.length ? lo : displayRowCount - 1;
      within = 0;
    }
    if (at < 0 || at >= displayRowCount) return;
    const offset = Math.min(within, spanAt(rows.offsets, at));
    const next = Math.max(0, rows.offsets[at] + offset - freeze.height);
    scrollRef.current = { ...scrollRef.current, top: next };
    const el = viewportRef.current;
    if (el) el.scrollTop = next * zoomRef.current;
  }, [displayRows, displayOfRow, displayRowCount, rows, freeze, path, sheet.name]);

  const { applyFilters, seedSheetFilters } = useGridFilters({
    path,
    sheet: sheet.name,
    views,
    scrollRef,
    autoFilter,
    filterPane,
    onFiltered,
    captureAnchor,
    pendingAnchor,
    visibleRows,
    setFilters,
    setVisibleRows,
  });

  /**
   * A sheet arriving — and a filter, and a zoom — moves the used range the
   * blank area is measured from, and none of those come through a scroll.
   *
   * Laid out rather than deferred, so the blank area is the new sheet's before
   * the frame that arrives with it is painted. Left to a passive effect the
   * first paint of a switch measured itself against the sheet being left, which
   * is the "wrong until you scroll it" frame: the paint runs off the metrics
   * this render produced, so the metrics have to be the new sheet's by then.
   */
  useLayoutEffect(() => {
    resizeVoidRef.current();
  }, [layoutSheet, zoom, baseColW, baseRowH, rowView, cols, rows]);

  /**
   * A column's left edge, for placing the shapes that float above the cells.
   *
   * A shape whose anchor column is past the sheet's extent — one this pass could
   * not place, since a one-cell anchor is only an offset the parser has to turn
   * back into a cell — keeps to the sheet's own right edge. Reading the
   * scroller's total put those shapes out in the blank area instead, which drew
   * the left of the drawing again to the right of the sheet.
   */
  const shapeColX = useCallback(
    (col: number) => (col >= 0 && col <= sheetColsGuess ? cols.offsets[col] : usedColsTotal),
    [cols, sheetColsGuess, usedColsTotal],
  );

  /**
   * The draw-space edge of the print area's own boundary.
   *
   * Unlike `shapeColX`/`shapeRowY` these do not stop at the sheet's extent: a
   * print area is allowed to reach past the last cell the sheet formats — that
   * is how a page is given room to breathe — and Excel draws its boundary out
   * there all the same. Clamping to the used range pulled the mark up by
   * however many rows the page ran past the data. It is measured out from the
   * used range rather than from `cols.total`, which now runs into the blank
   * area and would put the mark hundreds of columns too wide.
   */
  const printColX = useCallback(
    (col: number) =>
      col >= 0 && col <= sheetColsGuess
        ? cols.offsets[col]
        : usedColsTotal + (col - sheetColsGuess) * baseColW,
    [cols, sheetColsGuess, usedColsTotal, baseColW],
  );

  const printRowY = useCallback(
    (row: number) => {
      const display = displayOfRow(row);
      if (display >= 0 && display < displayRowCount) return rows.offsets[display];
      // A filtered view has no room to extrapolate in; the end of the rows on
      // screen is as far as the mark can honestly reach.
      if (rowView) return usedRowsTotal;
      return usedRowsTotal + (row - sheetRowsGuess) * baseRowH;
    },
    [displayOfRow, displayRowCount, rows, rowView, sheetRowsGuess, usedRowsTotal, baseRowH],
  );

  /**
   * A sheet row's top edge, for the same reason. A row a filter has hidden
   * takes the place of the next visible one, so a shape anchored to it shrinks
   * rather than disappearing — and a row past the extent keeps to the extent,
   * which is what `shapeColX` does for columns.
   */
  const shapeRowY = useCallback(
    (row: number) => {
      const last = Math.min(sheetRowsGuess, Math.max(0, row) + 4096);
      for (let probe = Math.max(0, row); probe <= last; probe += 1) {
        const display = displayOfRow(probe);
        if (display >= 0 && display < displayRowCount) return rows.offsets[display];
      }
      return usedRowsTotal;
    },
    [displayOfRow, displayRowCount, rows, sheetRowsGuess, usedRowsTotal],
  );

  const shapeColHidden = useCallback((col: number) => hiddenCols.has(col), [hiddenCols]);
  const shapeRowHidden = useCallback(
    (row: number) => hiddenRows.has(row) || displayOfRow(row) < 0,
    [hiddenRows, displayOfRow],
  );

  const styleAt = useCallback(
    (row: number, col: number): CellStyle | null => {
      if (!layout) return null;
      // Everything past the sheet's own extent is drawn plain, whatever the
      // file says about the rows and columns reaching into it. A row's style is
      // written for all 16,384 columns of that row and a column's for all
      // 1,048,576 rows of that column, so a table whose columns are ruled and
      // shaded would carry that ladder of rules and its shaded band on past the
      // end of its data — out into what should be empty. Only the extent takes
      // the file's formatting.
      if (row >= sheetRowsGuess || col >= sheetColsGuess) return null;
      const index =
        styleOfRow(layout.cellRuns, row, col) ??
        layout.rowStyles[row] ??
        styleOfColumn(layout.colStyles, col);
      const base = index === undefined ? null : (layout.styles[index] ?? null);
      return withFormat(base, formats?.get(formatKey(sheet.name, row, col)));
    },
    [layout, sheetRowsGuess, sheetColsGuess, formats, sheet.name],
  );

  /**
   * The ribbon reads the active cell the way Excel's does: what font and
   * alignment that cell is actually drawn with, overlays included.
   */
  useEffect(() => {
    const at = selectionAnchor(selection);
    const style = styleAt(at.row, at.col);
    onActiveStyle?.({
      style,
      family: style?.family ?? fontFamily,
      sizePx: style?.sizePx ?? fontSize,
    });
  }, [selection, styleAt, onActiveStyle, fontFamily, fontSize]);

  const mergeAt = useCallback(
    (row: number, col: number): MergeRect | null =>
      merges.find(
        (merge) =>
          row >= merge.row &&
          row < merge.row + merge.rows &&
          col >= merge.col &&
          col < merge.col + merge.cols,
      ) ?? null,
    [merges],
  );

  /** Selection always lands on a merge's anchor, never inside one. */
  const select = useCallback(
    (row: number, col: number) => {
      const merge = mergeAt(row, col);
      onSelect({
        kind: "cell",
        row: merge ? merge.row : row,
        col: merge ? merge.col : col,
      });
    },
    [mergeAt, onSelect],
  );

  /**
   * The block two cells describe, widened until every merged region it touches
   * is covered whole.
   *
   * Excel does not let a selection hold part of a merged cell: a rectangle that
   * cuts into one grows to that region's far edge, and the active cell stays
   * the corner the block was pinned at — snapped to its own merge's anchor.
   * (Measured with COM: selecting `A1:C3` against a `C3:D4` merge leaves a 4x4
   * selection, and selecting `C4` — inside the merge — leaves `C3:D4`.) A block
   * that comes out as exactly one merged region is that cell, not a range, so it
   * keeps the single cell's ring rather than a block's wash.
   */
  const rangeWithMerges = useCallback(
    (from: CellPos, to: CellPos): Area => {
      const start = mergeAt(from.row, from.col);
      let top = Math.min(from.row, to.row);
      let left = Math.min(from.col, to.col);
      let bottom = Math.max(from.row, to.row);
      let right = Math.max(from.col, to.col);
      // The block is pinned at `from`, so its own merge belongs to it even when
      // the block grows up or left and the rectangle would leave it behind.
      if (start) {
        top = Math.min(top, start.row);
        left = Math.min(left, start.col);
        bottom = Math.max(bottom, start.row + start.rows - 1);
        right = Math.max(right, start.col + start.cols - 1);
      }
      // One merge can push the rectangle into another, so this settles rather
      // than scanning once: every region the finished block crosses is whole.
      for (let grew = true; grew;) {
        grew = false;
        for (const merge of merges) {
          const mergeBottom = merge.row + merge.rows - 1;
          const mergeRight = merge.col + merge.cols - 1;
          if (mergeBottom < top || merge.row > bottom) continue;
          if (mergeRight < left || merge.col > right) continue;
          if (
            merge.row >= top &&
            merge.col >= left &&
            mergeBottom <= bottom &&
            mergeRight <= right
          ) {
            continue;
          }
          top = Math.min(top, merge.row);
          left = Math.min(left, merge.col);
          bottom = Math.max(bottom, mergeBottom);
          right = Math.max(right, mergeRight);
          grew = true;
        }
      }
      if (
        start &&
        start.row === top &&
        start.col === left &&
        start.rows === bottom - top + 1 &&
        start.cols === right - left + 1
      ) {
        return { kind: "cell", row: start.row, col: start.col };
      }
      if (top === bottom && left === right) return { kind: "cell", row: top, col: left };
      return {
        kind: "range",
        row: top,
        col: left,
        rows: bottom - top + 1,
        cols: right - left + 1,
        anchor: start ? { row: start.row, col: start.col } : from,
        // The corner the next Shift press walks from: the one on the side the
        // pointer went to.
        edge: {
          row: to.row >= from.row ? bottom : top,
          col: to.col >= from.col ? right : left,
        },
      };
    },
    [mergeAt, merges],
  );

  /** The cell lookups every hook that reads cells, rather than draws them, goes through. */
  const lookups: SheetLookups = { cellAt, styleAt, mergeAt };
  const selectCommands: SelectCommands = { onSelect, select, rangeWithMerges };

  /**
   * Ctrl+arrow: Excel's jump to the edge of the data.
   *
   * The backend says where the run in that direction ends; nothing ahead at all
   * is answered with the sheet's own edge, which is what Excel's Ctrl+End means
   * by the last cell too. A block keeps its anchor under Shift and collapses to
   * the cell it lands on without it, and a run of whole rows or columns — which
   * has only the one axis it runs along — slides along that axis, measured from
   * the cell the run's own edge sits on. Shift measures from the block's own
   * far end, so each press carries the block on rather than redrawing it.
   */
  const jumpToEdge = useCallback(
    async (dir: "up" | "down" | "left" | "right", extend: boolean) => {
      const sheetRows = Math.max(sheet.rows, layout?.rows ?? 0);
      const sheetCols = Math.max(sheet.cols, layout?.cols ?? 0);
      const from = selectionAnchor(selection);
      /**
       * Where Shift's press measures from: the block's own far end. The anchor
       * stays put through the whole run, so jumping from it again would only
       * ever redraw the same block — Excel's block walk leaves from the edge,
       * which is what lets repeated presses accumulate and a press back
       * retrace.
       */
      const start = !extend
        ? from
        : selection.kind === "range"
          ? selection.edge
          : selection.kind === "row"
            ? { row: selection.edge, col: from.col }
            : selection.kind === "column"
              ? { row: from.row, col: selection.edge }
              : from;
      const vertical = dir === "up" || dir === "down";
      let to: CellPos | null = null;
      try {
        to = await edgeCell(path, sheet.name, start.row, start.col, dir);
      } catch {
        // The backend is gone, and the sheet's own edge is still the answer
        // Excel would give from a cell with nothing after it.
      }
      const row = to?.row ?? (vertical ? (dir === "up" ? 0 : sheetRows - 1) : start.row);
      const col = to?.col ?? (vertical ? start.col : dir === "left" ? 0 : sheetCols - 1);

      // A run of whole rows or columns moves along the one axis it has; the
      // direction across it has nothing there for it to select. Shift grows the
      // run to the edge rather than moving it, as it does by one on its own.
      if (selection.kind === "row") {
        if (!vertical) return;
        if (extend) {
          onSelect(rowsBetween(selection.anchor, row));
          return;
        }
        const step = Math.max(
          -selection.row,
          Math.min(sheetRows - selection.row - selection.rows, row - selection.row),
        );
        onSelect(rowsBetween(selection.anchor + step, selection.edge + step));
        return;
      }
      if (selection.kind === "column") {
        if (vertical) return;
        if (extend) {
          onSelect(colsBetween(selection.anchor, col));
          return;
        }
        const step = Math.max(
          -selection.col,
          Math.min(sheetCols - selection.col - selection.cols, col - selection.col),
        );
        onSelect(colsBetween(selection.anchor + step, selection.edge + step));
        return;
      }
      if (extend)
        onSelect(
          rangeWithMerges(selection.kind === "range" ? selection.anchor : from, { row, col }),
        );
      else select(row, col);
    },
    [
      selection,
      path,
      sheet.name,
      sheet.rows,
      sheet.cols,
      layout,
      onSelect,
      select,
      rangeWithMerges,
    ],
  );

  /** Both of the ribbon's toggles read what is in force, not what was asked. */
  useEffect(() => {
    onFrozenChange?.({ rows: frozenRowCount, cols: frozenColCount });
  }, [frozenRowCount, frozenColCount, onFrozenChange]);

  useEffect(() => {
    onFilterState?.(autoFilter !== null);
  }, [autoFilter, onFilterState]);

  // --- the client box, and the canvases scaled to it ---
  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const measure = () => {
      sizeRef.current = { width: el.clientWidth, height: el.clientHeight };
      setBox((prev) =>
        prev.width === el.clientWidth && prev.height === el.clientHeight
          ? prev
          : { width: el.clientWidth, height: el.clientHeight },
      );
      // The bar still occupies its height whatever the clipping above it does,
      // so this reads the same before and after the scroller is grown.
      setHBarHeight(hideHScroll ? el.offsetHeight - el.clientHeight : 0);
      const dpr = window.devicePixelRatio || 1;
      dprRef.current = dpr;
      for (const canvas of [baseRef.current, overlayRef.current]) {
        if (!canvas) continue;
        // The backing store is in device pixels; the CSS box stays in CSS ones,
        // or the canvas would be laid out at its device size.
        canvas.width = Math.max(1, Math.round(el.clientWidth * dpr));
        canvas.height = Math.max(1, Math.round(el.clientHeight * dpr));
        canvas.style.width = `${el.clientWidth}px`;
        canvas.style.height = `${el.clientHeight}px`;
      }
      paintRef.current("both");
      // A wider window is more blank area to want than it had before.
      resizeVoidRef.current();
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    return () => observer.disconnect();
    // Hiding the horizontal scrollbar gives the cells that much more height
    // without changing the scroller's own box, which no observer here sees.
  }, [hideHScroll]);

  useEffect(() => {
    onViewport?.(viewportRef.current);
    return () => onViewport?.(null);
  }, [onViewport]);

  // Fonts land after the first paint on a cold start, and canvas does not
  // reflow the way the DOM did — so the metrics have to be dropped and
  // everything drawn again once they are in.
  useEffect(() => {
    let cancelled = false;
    void document.fonts?.ready.then(() => {
      if (cancelled) return;
      clearTextCaches();
      paintRef.current("both");
    });
    return () => {
      cancelled = true;
    };
  }, []);

  useGridWheel({
    viewport,
    paneAtRef,
    onZoom,
    split: splitState,
    metrics,
    rowsTotal: rows.total,
    colsTotal: cols.total,
    pageLayerRef,
    paneLayers,
    layoutReady,
    paneCount,
  });

  // --- paint scheduling ---
  const rafRef = useRef(0);
  const pendingLayers = useRef<"both" | "overlay">("overlay");
  const schedule = useCallback((layers: "both" | "overlay") => {
    if (layers === "both") pendingLayers.current = "both";
    if (rafRef.current) return;
    rafRef.current = requestAnimationFrame(() => {
      rafRef.current = 0;
      const next = pendingLayers.current;
      pendingLayers.current = "overlay";
      paintRef.current(next);
    });
  }, []);

  /**
   * The pending repaint, if one is scheduled. Cancelling without clearing the
   * id would leave `schedule` believing a frame was still queued and it would
   * return early for ever — which is exactly what a StrictMode mount/unmount/
   * mount did, killing every scroll and sheet-switch repaint.
   */
  useEffect(
    () => () => {
      cancelAnimationFrame(rafRef.current);
      rafRef.current = 0;
    },
    [],
  );

  const paintRef = useRef<(layers: "both" | "overlay") => void>(() => {});

  const { copiedRef, antsRef, copySelection } = useGridClipboard({
    schedule,
    selection,
    lookups,
    path,
    sheet: sheet.name,
    sheetRowCount: sheetRowsGuess,
    sheetColCount: sheetColsGuess,
    layout,
    unshownRows,
    hiddenCols,
    fontFamily,
    fontSize,
  });

  const { handleScroll, restoreSheetView } = useGridScroll({
    viewport,
    scrollRef,
    views,
    path,
    sheet: sheet.name,
    zoom,
    onZoom,
    paintRef,
    schedule,
    refreshRowHeader,
    resizeVoid: resizeVoidRef,
    seeded,
    metrics,
    freeze,
  });

  /** The setters a sheet's arrival seeds through; stable for the life of the grid. */
  const sheetSessionSetters: SheetSessionSetters = {
    setLayout,
    setLayoutSheet,
    setBaseColW,
    setBaseRowH,
    setFontFamily,
    setFontSize,
    setShowGrid: onShowGrid,
    setShowHeadings: onShowHeadings,
    setHiddenOverride,
    setColOverrides,
    setRowOverrides,
    setShapeMoves,
    setAutoRowH,
  };

  useSheetSession({
    path,
    sheet: sheet.name,
    revision,
    views,
    followedRef,
    selectionRef,
    seeded,
    scrollRef,
    shapeMovesKey,
    setters: sheetSessionSetters,
    state: { colOverrides, rowOverrides, hiddenOverride, shapeMoves },
    touchedCols,
    touchedRows,
    restoreSheetView,
    seedSheetFilters,
  });

  const {
    editing,
    editingRef,
    editorRef,
    closeEditor,
    openEditor,
    valueList,
    valueListRef,
    valueListTrigger,
    valueListReturn,
    closeValueList,
    openValueList,
    handleDropdownPress,
    dropdownRuleAt,
  } = useGridEditing({
    path,
    sheet: sheet.name,
    selection,
    layout,
    lookups,
    metrics,
    freeze,
    viewport,
    schedule,
    onTextColor,
    onFormatColor,
    textColorVia,
  });

  /**
   * Taken on `window`, not in the viewport's own handler.
   *
   * A press that follows a click on the toolbar or on the start page lands on the
   * body, where the browser's own select-all highlights the page's DOM, leaves
   * the sheet unselected, and leaves that highlight behind afterwards.
   *
   * While the field over a cell is open it is the thing being worked on, and
   * Ctrl+A belongs to it — every time it is pressed, as it is in Excel, rather
   * than walking out to the region and then to the whole sheet. Selecting its
   * text here rather than leaving it to the browser is what makes that hold
   * whether or not the field happens to be the thing holding the focus: a field
   * that lost it would otherwise be answering this as the sheet.
   */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== "a") return;
      const field = editorRef.current;
      if (editingRef.current && field) {
        event.preventDefault();
        field.focus({ preventScroll: true });
        const range = document.createRange();
        range.selectNodeContents(field);
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(range);
        return;
      }
      const target = event.target as HTMLElement | null;
      if (target?.closest("input, textarea, [contenteditable]")) return;
      event.preventDefault();
      void selectAll();
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [selectAll, editorRef, editingRef]);

  /**
   * Alt+; — Excel's "select visible cells only": the selection narrowed to the
   * cells that are not hidden, so a copy carries only what is on screen. The
   * field over a cell keeps the key, as it keeps every other.
   */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (!event.altKey || event.ctrlKey || event.metaKey) return;
      if (event.key !== ";" && event.code !== "Semicolon") return;
      if (editingRef.current) return;
      const target = event.target as HTMLElement | null;
      if (target?.closest("input, textarea, [contenteditable]")) return;
      const next = visibleOnly(selection, unshownRows, hiddenCols);
      if (!next) return;
      event.preventDefault();
      onSelect(next);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [selection, unshownRows, hiddenCols, onSelect, editingRef]);

  // The first paint of a sheet has no scroll event to size the band, and the
  // row count changes when a filter does.
  useEffect(() => {
    refreshRowHeader();
  }, [refreshRowHeader, layout, layoutSheet, sheet.name, rowView]);

  /** Repaint the block layer whenever the data, the layout or the sheet moves. */
  useEffect(() => {
    schedule("both");
  }, [
    schedule,
    version,
    layout,
    layoutSheet,
    pageBreak,
    cols,
    rows,
    colOverrides,
    rowOverrides,
    baseColW,
    baseRowH,
    showGrid,
    showHeadings,
    fontFamily,
    fontSize,
    filters,
    visibleRows,
    path,
    sheet.name,
    marks,
    formats,
    textColors,
    splitGeometry,
    splitBands,
  ]);

  /**
   * A selection change is the cheap one: the overlay alone.
   *
   * Painted from a layout effect, and synchronously, rather than from a passive
   * effect scheduled onto the next frame. The canvas IS this component's
   * output, so waiting for a deferred callback made the ring visibly trail the
   * click while the cell layer — driven straight from the scroll handler —
   * stayed ahead of it.
   */
  useLayoutEffect(() => {
    paintRef.current("overlay");
  }, [selection, focusAt, focusCell]);

  /**
   * Where the cross belongs after this selection arrived.
   *
   * A jump — `reveal` is the app's token for one, bumped by a search hit, Go To
   * and the name box, and by nothing else — puts it on the cell it landed on
   * whether or not the switch is on: the jump is the one time the reader did
   * not choose where to look. Any other move has read the answer already, so
   * the cross goes back to being the switch's business.
   *
   * One effect rather than two, because both fire in the same commit: a jump
   * changes the selection as well as the token, and a separate "did the cursor
   * move?" effect would then clear what the jump had just set.
   */
  useLayoutEffect(() => {
    if ((reveal ?? 0) !== localReveal.current) {
      localReveal.current = reveal ?? 0;
      const at = selectionAnchor(selection);
      setFocusAt({ row: at.row, col: at.col });
      return;
    }
    if (focusAt && !sameCursor(focusAt, selection)) setFocusAt(null);
  }, [reveal, selection, focusAt]);

  /**
   * Brings the selected cell into view.
   *
   * Moving the selection with the keyboard, from a search hit or from Go To has
   * to carry the view with it, or the cursor walks off the bottom of a screen
   * that never moves — which is what a selected row or column did too.
   *
   * Nothing else moves it. A sheet that arrives has had its view put back where
   * it was left, and a jump that lands on another sheet is the one kind of
   * arrival whose cursor *was* asked for.
   */
  useEffect(() => {
    const el = viewportRef.current;
    if (!el || !layoutReady) return;
    const asked = (reveal ?? 0) !== revealRef.current;
    revealRef.current = reveal ?? 0;
    const follow = asked || selection !== followedRef.current;
    followedRef.current = selection;
    if (!follow) return;
    const factor = zoom / 100;

    /**
     * A split pane has its own band position, so the cursor is carried into
     * view in the focused pane by moving that pane's row or column band —
     * the scroller's own position is not a pane's in a split.
     */
    if (splitGeometry && splitBands) {
      const pane = splitPanes(
        splitGeometry,
        el.clientWidth / factor,
        el.clientHeight / factor,
        splitBands,
        headerW,
        headerH,
      ).find((one) => one.id === splitFocus);
      if (pane) {
        const at = activeArea(selection);
        const moving =
          at.kind === "range" ? at.edge : at.kind === "cell" ? { row: at.row, col: at.col } : null;
        const atRow =
          at.kind === "column" ? -1 : moving ? moving.row : at.kind === "row" ? at.edge : -1;
        const atCol =
          at.kind === "row" ? -1 : moving ? moving.col : at.kind === "column" ? at.edge : -1;
        const bodyH = Math.max(0, pane.height - headerH);
        const bodyW = Math.max(0, pane.width - headerW);
        let top = pane.offset.top;
        let left = pane.offset.left;
        if (atRow >= 0) {
          const display = displayOfRow(atRow);
          if (display >= 0) {
            const cellTop = rows.offsets[display] ?? 0;
            const cellBottom = cellTop + spanAt(rows.offsets, display);
            if (cellTop < top) top = cellTop;
            else if (cellBottom > top + bodyH) top = cellBottom - bodyH;
          }
        }
        if (atCol >= 0) {
          const cellLeft = cols.offsets[atCol] ?? 0;
          const cellRight = cellLeft + spanAt(cols.offsets, atCol);
          if (cellLeft < left) left = cellLeft;
          else if (cellRight > left + bodyW) left = cellRight - bodyW;
        }
        const hasX = splitGeometry.x > headerW;
        const hasY = splitGeometry.y > headerH;
        const bottom = splitFocus === "bl" || splitFocus === "br";
        const right = splitFocus === "tr" || splitFocus === "br";
        const v = Math.max(0, Math.min(rows.total, top));
        const h = Math.max(0, Math.min(cols.total, left));
        setSplitBands((prev) =>
          prev
            ? {
                ...prev,
                ...(hasY && bottom ? { vBottom: v } : { vTop: v }),
                ...(hasX && right ? { hRight: h } : { hLeft: h }),
              }
            : prev,
        );
      }
      return;
    }

    const viewH = el.clientHeight;
    const viewW = el.clientWidth;

    // A block follows its edge rather than its rectangle, which for one growing
    // leftward is the wrong corner: the edge is the end the pointer and the
    // keyboard walk, so an extension carries it into view as it goes. A
    // Ctrl+clicked selection follows the area just added, that being the one
    // being looked at.
    const at = activeArea(selection);
    const moving =
      at.kind === "range" ? at.edge : at.kind === "cell" ? { row: at.row, col: at.col } : null;
    const atRow =
      at.kind === "column" ? -1 : moving ? moving.row : at.kind === "row" ? at.edge : -1;
    const atCol =
      at.kind === "row" ? -1 : moving ? moving.col : at.kind === "column" ? at.edge : -1;

    // Scrolling *up* to a cell means matching its offset, not the offset plus
    // the gutter: the gutter scrolls with the content and would leave the cell
    // tucked behind the header.
    if (atRow >= 0) {
      const display = displayOfRow(atRow);
      if (display >= 0) {
        // A pinned row is always in view; one in the scrolling area has to
        // clear the frozen band above it, not just the scroll offset.
        if (display >= freeze.rows) {
          const frozen = freeze.height * factor;
          const top = (rows.offsets[display] ?? 0) * factor;
          const bottom =
            (headerH + (rows.offsets[Math.min(display + 1, displayRowCount)] ?? 0)) * factor;
          if (top < el.scrollTop + frozen) el.scrollTop = top - frozen;
          else if (bottom > el.scrollTop + viewH) el.scrollTop = bottom - viewH;
        }
      }
    }
    if (atCol >= 0 && atCol >= freeze.cols) {
      const frozen = freeze.width * factor;
      const left = (cols.offsets[atCol] ?? 0) * factor;
      const right = (headerW + (cols.offsets[Math.min(atCol + 1, sheetColsGuess)] ?? 0)) * factor;
      if (left < el.scrollLeft + frozen) el.scrollLeft = left - frozen;
      else if (right > el.scrollLeft + viewW) el.scrollLeft = right - viewW;
    }
  }, [
    selection,
    rows,
    cols,
    displayOfRow,
    displayRowCount,
    sheetColsGuess,
    zoom,
    layoutReady,
    reveal,
    freeze,
    headerW,
    headerH,
    splitGeometry,
    splitBands,
    splitFocus,
  ]);

  /**
   * Zoom to Selection: fits the selection to the window and puts its top-left
   * corner at the view's. A block is fitted by both sides; a run of whole rows
   * by its height and a run of whole columns by its width, which is what Excel
   * does — either way, the other axis is the whole sheet and not the thing to
   * fit. The header bands count toward the fit because they scale with the
   * zoom, so a selection that just fits at 100% overflows once they grow.
   *
   * A merged cell is one cell to the selection and a block on screen, so the
   * fit measures the merge: Excel fits all of G9:AM14 when G9 is selected.
   */
  const zoomToSelectionRef = useRef(zoomToSelection ?? 0);
  useEffect(() => {
    const token = zoomToSelection ?? 0;
    if (token === zoomToSelectionRef.current) return;
    zoomToSelectionRef.current = token;
    const el = viewportRef.current;
    // A window laid out at no size (hidden or just opened) has nothing to fit.
    if (!el || !layoutReady || el.clientWidth <= 0 || el.clientHeight <= 0) return;

    const area = activeArea(selection);
    const merged = area.kind === "cell" ? mergeAt(area.row, area.col) : null;
    const rowSpan: [number, number] | null = merged
      ? [merged.row, merged.row + merged.rows - 1]
      : spanOfArea(area, true);
    const colSpan: [number, number] | null = merged
      ? [merged.col, merged.col + merged.cols - 1]
      : spanOfArea(area, false);

    let selW = 0;
    if (colSpan) {
      // A hidden column measures zero, so it takes no room in the fit.
      for (let col = colSpan[0]; col <= colSpan[1]; col += 1) {
        selW += spanAt(cols.offsets, col);
      }
    }
    let selH = 0;
    if (rowSpan) {
      const first = displayOfRow(rowSpan[0]);
      const last = displayOfRow(rowSpan[1]);
      if (first >= 0 && last >= 0) {
        selH = (rows.offsets[last + 1] ?? rows.total) - (rows.offsets[first] ?? 0);
      } else {
        // An end is hidden or filtered out: walk the rows that remain, whose
        // sizes may differ from each other.
        for (let row = rowSpan[0]; row <= rowSpan[1]; row += 1) {
          const display = displayOfRow(row);
          if (display >= 0) selH += spanAt(rows.offsets, display);
        }
      }
    }

    const fitW = colSpan ? el.clientWidth / (selW + headerW) : Infinity;
    const fitH = rowSpan ? el.clientHeight / (selH + headerH) : Infinity;
    const percent = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, Math.floor(Math.min(fitW, fitH) * 100)));

    const firstRow = rowSpan ? displayOfRow(rowSpan[0]) : -1;
    const firstCol = colSpan ? colSpan[0] : -1;
    scrollRef.current = {
      top:
        firstRow >= 0
          ? Math.max(
              0,
              (rows.offsets[firstRow] ?? 0) - (firstRow < freeze.rows ? 0 : freeze.height),
            )
          : 0,
      left:
        firstCol >= 0
          ? Math.max(0, (cols.offsets[firstCol] ?? 0) - (firstCol < freeze.cols ? 0 : freeze.width))
          : 0,
    };
    onZoom(percent);
  }, [
    zoomToSelection,
    layoutReady,
    selection,
    rows,
    cols,
    displayOfRow,
    headerW,
    headerH,
    freeze,
    mergeAt,
    onZoom,
  ]);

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
   * The DOM the paint pass writes into, and the readout it feeds, kept as two
   * groups so the hook is about what it draws rather than where each layer
   * happens to live.
   */
  const paintLayers = useMemo<GridLayers>(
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

  const paintReadout = useMemo<PaintReadout>(
    () => ({ perf, readoutOnRef, lastReadoutTick, setReadoutTick }),
    [perf, readoutOnRef, lastReadoutTick, setReadoutTick],
  );

  const paint = useGridPaint({
    viewInput,
    ensureBlocks,
    printColX,
    printRowY,
    freeze,
    dprRef,
    layers: paintLayers,
    readout: paintReadout,
  });

  paintRef.current = paint;

  // --- publishers ---
  useEffect(() => {
    onDetail?.(selection.kind === "cell" ? cellAt(selection.row, selection.col) : null);
  }, [onDetail, cellAt, selection, version]);

  useEffect(() => {
    const sheetRows = Math.max(sheet.rows, layout?.rows ?? 0);
    const sheetCols = Math.max(sheet.cols, layout?.cols ?? 0);
    onExtent?.(sheetRows, sheetCols);
  }, [onExtent, sheet.rows, sheet.cols, layout]);

  useEffect(() => {
    onPageSetup?.(layout?.pageSetup ?? null);
  }, [onPageSetup, layout]);

  // --- hit testing ---
  /**
   * What is under a viewport point: a cell, or one of the gutter strips. The
   * DOM renderer read the `data-gutter` attribute off the element under the
   * cursor; with the gutters painted there is no element, so the classification
   * is by coordinate.
   */
  const hitAt = useCallback(
    (clientX: number, clientY: number): Hit => {
      const el = viewportRef.current;
      if (!el) return null;
      return hitTestAt(
        el,
        {
          zoom: zoomRef.current,
          headerW,
          headerH,
          freeze,
          splitGeometry,
          splitBands,
          bandOffset,
          size: sizeRef.current,
          cols,
          rows,
          colCount,
          rowCount,
          sheetRowOf,
        },
        clientX,
        clientY,
      );
    },
    [
      cols,
      rows,
      colCount,
      rowCount,
      sheetRowOf,
      freeze,
      headerW,
      headerH,
      splitGeometry,
      splitBands,
      bandOffset,
      viewportRef,
      zoomRef,
    ],
  );

  /**
   * What the outline chrome under a point does when pressed: a group's +/-,
   * or one of the corner buttons that opens every group to a level. Null for
   * everything else, so the press falls through to the usual selection.
   */
  const outlineActionAt = useCallback(
    (clientX: number, clientY: number): OutlineAction | null => {
      const el = viewportRef.current;
      if (!el) return null;
      return outlineHitAt(
        el,
        {
          zoom: zoomRef.current,
          headerW,
          headerH,
          rowHeaderW,
          colGutter,
          rowGutter,
          freeze,
          outlineRows,
          outlineCols,
          hiddenRows,
          hiddenCols,
          displayOfRow,
          rows,
          cols,
        },
        clientX,
        clientY,
      );
    },
    [
      outlineRows,
      outlineCols,
      hiddenRows,
      hiddenCols,
      displayOfRow,
      rows,
      cols,
      freeze,
      headerW,
      headerH,
      colGutter,
      rowGutter,
      rowHeaderW,
      viewportRef,
      zoomRef,
    ],
  );

  /** Applies an outline press, as a session-only change like hiding a row. */
  const applyOutlineAction = (action: OutlineAction) => {
    const isRows = action.kind === "rowGroup" || action.kind === "rowLevel";
    const lineOutline = isRows ? outlineRows : outlineCols;
    if (!lineOutline) return;
    onEdit?.();
    if (action.kind === "rowLevel" || action.kind === "colLevel") {
      // Excel's corner buttons show up to their own level and close what is
      // deeper, whatever each group had been left at.
      setHiddenOverride((prev) => {
        const map = new Map(isRows ? prev.rows : prev.cols);
        for (const [line, level] of lineOutline.levels) map.set(line, level > action.level);
        return isRows ? { ...prev, rows: map } : { ...prev, cols: map };
      });
      return;
    }
    const group = action.group;
    const hidden = isRows ? hiddenRows : hiddenCols;
    const open = isRows
      ? groupOpen(group, hidden, displayOfRow)
      : (() => {
          for (let col = group.from; col <= group.to; col += 1) {
            if (!hiddenCols.has(col)) return true;
          }
          return false;
        })();
    const lines = groupToggleLines(group, (line) => lineOutline.levels.get(line) ?? 0, open);
    setHiddenOverride((prev) => {
      const map = new Map(isRows ? prev.rows : prev.cols);
      // Open now means the click closes it, so the line's new hidden state is
      // exactly whether the group was open.
      for (const line of lines) map.set(line, open);
      return isRows ? { ...prev, rows: map } : { ...prev, cols: map };
    });
  };

  /**
   * The selection a drag from `anchor` has reached, or null when it has not
   * reached anything new — which is what keeps a click that never moved a click
   * rather than a one-cell block.
   *
   * A gutter drag follows the pointer's row or column wherever it goes, the
   * sheet included: Excel keeps selecting rows after the pointer leaves the
   * gutter, and only the end it started from stays put.
   */
  /**
   * The rows or columns a heading acts on: everything the selection reaches
   * along that axis, or null when it reaches none — which is what makes a
   * right-click take the single heading it landed on instead.
   *
   * Where inside that stretch the pointer landed does not matter, and requiring
   * it to be inside was the bug: the heading under the pointer is not always the
   * one the reader meant — the sheet may have scrolled, or the pointer may have
   * drifted a column — and the command then acted on that one column, over the
   * three that were plainly selected on screen.
   *
   * The selection need not be a run of whole rows either. A block of cells
   * hides every row it spans, the way Excel does it. The other way round says
   * nothing: a column selection reaches every row there is.
   */
  const headerSpan = (kind: "row" | "col"): [number, number] | null => {
    const rows = kind === "row";
    let from = Number.POSITIVE_INFINITY;
    let to = Number.NEGATIVE_INFINITY;
    for (const area of areasOf(selection)) {
      const span = spanOfArea(area, rows);
      if (!span) continue;
      from = Math.min(from, span[0]);
      to = Math.max(to, span[1]);
    }
    return from <= to ? [from, to] : null;
  };

  /**
   * Hides or shows a run, for this session only. The selection is left where it
   * is, so Hide followed by Unhide on the same run puts it straight back the way
   * Excel does.
   */
  const setHeaderHidden = (hidden: boolean) => {
    const target = menuTargetRef.current;
    if (!target) return;
    onEdit?.();
    const rows = target.kind === "row";
    let [from, to] = headerSpan(target.kind) ?? [target.index, target.index];
    if (!hidden) {
      /**
       * Showing takes in the hidden run that touches the selection. A hidden
       * row has no height, so there is no way to point at one: the only heading
       * the pointer can reach is the row beside it, and acting on that alone
       * left the run impossible to bring back.
       */
      const set = rows ? hiddenRows : hiddenCols;
      while (from > 0 && set.has(from - 1)) from -= 1;
      while (set.has(to + 1)) to += 1;
    }
    const key = rows ? "rows" : "cols";
    setHiddenOverride((current) => {
      const next = new Map(current[key]);
      for (let index = from; index <= to; index += 1) next.set(index, hidden);
      return { ...current, [key]: next };
    });
  };

  const { autofitColumn, autofitRows } = useGridSizing({
    onEdit,
    path,
    sheet: sheet.name,
    cache,
    fontFamily,
    fontSize,
    cols,
    lookups,
    baseColW,
    baseRowH,
    layout,
    layoutSheet,
    seeded,
    version,
    sheetRowCount: sheetRowsGuess,
    sheetColCount: sheetColsGuess,
    hiddenRows,
    rowOverrides,
    writes: { touchedCols, touchedRows, setColOverrides, setRowOverrides, setAutoRowH },
  });

  /** The in-cell list's handles, as the key handler reads them. */
  const inCellList = {
    open: valueList !== null,
    trigger: valueListTrigger,
    return: valueListReturn,
    ref: valueListRef,
  };

  const handleKeyDown = useGridKeys({
    sheetRowCount: sheetRowsGuess,
    sheetColCount: sheetColsGuess,
    rowCount,
    colCount,
    baseRowH,
    metrics,
    viewport,
    selection,
    selectCommands,
    mergeAt,
    hiddenRows,
    hiddenCols,
    dropdownRuleAt,
    openValueList,
    valueList: inCellList,
    onSheetStep,
    jumpToEdge,
    copySelection,
  });

  /**
   * The cell's text, but only if it does not fit — canvas has no native
   * `title`, so the DOM renderer's hover readout has to be built here. Only a
   * truncated cell gets one: "the value you cannot see" is the question a hover
   * answers, and reproducing a title on every cell would mean hit-testing and
   * a tooltip for a string that is already on screen.
   */
  const outlineAt = (clientX: number, clientY: number) =>
    outlineActionAt(clientX, clientY) !== null;
  const pressOutline = (clientX: number, clientY: number) => {
    const action = outlineActionAt(clientX, clientY);
    if (!action) return false;
    applyOutlineAction(action);
    return true;
  };

  /**
   * A grip's own writes, kept here so the pointer hook speaks of widths and
   * heights rather than of React state — and the touched sets stay the thing
   * that tells the reader's sizes from the file's.
   */
  const resizeColumns = useCallback((indices: number[], width: number) => {
    for (const col of indices) touchedCols.current.add(col);
    setColOverrides((prev) => {
      const map = new Map(prev);
      for (const col of indices) map.set(col, width);
      return map;
    });
  }, []);
  const resizeRows = useCallback((indices: number[], height: number) => {
    for (const row of indices) touchedRows.current.add(row);
    setRowOverrides((prev) => {
      const map = new Map(prev);
      for (const row of indices) map.set(row, height);
      return map;
    });
  }, []);
  /** Hides or shows lines dragged to zero width (or dragged back out of it). */
  const setLinesHidden = useCallback((kind: "col" | "row", indices: number[], hidden: boolean) => {
    const key = kind === "col" ? "cols" : "rows";
    setHiddenOverride((prev) => {
      const map = new Map(prev[key]);
      for (const index of indices) map.set(index, hidden);
      return { ...prev, [key]: map };
    });
  }, []);

  const { updateHover, clearHover, showNoteFor } = useGridHover({
    viewport,
    scrollRef,
    metrics,
    freeze,
    sheetColCount: sheetColsGuess,
    lookups,
    fontFamily,
    fontSize,
    notesByCell,
    noteBox,
    showNote,
    noteTipRef,
    setTip,
  });

  const {
    handleClick,
    handleDoubleClick,
    handleContextMenu,
    handlePointerDown,
    handlePointerDownCapture,
    handlePointerMove,
    handlePointerLeave,
  } = useGridPointer({
    viewport,
    paneAtRef,
    scrollRef,
    split: splitState,
    metrics,
    sheetRowCount: sheetRowsGuess,
    sheetColCount: sheetColsGuess,
    sheetKey: sheetIdentity(path, sheet.name),
    minRowH,
    hiddenCols,
    hiddenRows,
    selection,
    selectCommands,
    mergeAt,
    hitAt,
    headerSpan,
    aimMenuAt,
    onMiniToolbar,
    setSplitFocus,
    handleDropdownPress,
    outlineAt,
    pressOutline,
    updateHover,
    clearHover,
    schedule,
    onEdit,
    onResizeGuide: setResizeGuide,
    editors: {
      resizeColumns,
      resizeRows,
      setLinesHidden,
      openEditor,
      autofitColumn,
      autofitRows,
    },
  });

  /**
   * A note the reader is pointing at in the notes sidebar, shown in the sheet
   * as hovering its cell would. Leaving the entry takes it away again.
   */
  useEffect(() => {
    if (!previewNote) {
      showNote(null);
      return;
    }
    const note = notesByCell.get(cellKey(sheetColsGuess, previewNote.row, previewNote.col));
    if (note) showNoteFor(note);
    // `showNote`/`showNoteFor` are rebuilt every render and close over the
    // note box's own state; depending on them would re-run this on every one of
    // those renders. What actually decides the preview is the cell it is on.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [previewNote, notesByCell, sheetColsGuess]);

  /** Whether the hidden readout is on; Ctrl+Shift+D flips it. */
  const readoutOn = useSyncExternalStore(subscribeShapeDebug, shapeDebugEnabled);
  readoutOnRef.current = readoutOn;

  /**
   * What the hidden readout prints, for the panel `debugPanels.ts` toggles.
   *
   * Gathered here because this is where the layout is known: `styleAt` applies
   * the same cell → row → column rule the drawing does, so what is printed is
   * what is on screen.
   *
   * `import.meta.env.DEV` first, so a packaged build drops the whole block, and
   * the toggle second, so it is not built on every selection change while
   * nobody is looking at it.
   */
  const debugFacts: ShapeDebugFacts | null = useMemo(() => {
    if (!import.meta.env.DEV || !readoutOn) return null;
    // Read so the memo recomputes when the paint counters move: they live in
    // a ref, which on its own is invisible to this dependency list.
    void readoutTick;
    return debugFactsOf({
      on: readoutOn,
      selection,
      displayOfRow,
      styleAt,
      cellAt,
      merges,
      cols,
      rows,
      outsidePrint,
      fontSize,
      fontFamily,
      sheet: sheet.name,
      sheetRows: sheetRowsGuess,
      sheetCols: sheetColsGuess,
      layout,
      baseColW,
      baseRowH,
      showGrid,
      colWidths: colOverrides,
      printArea,
      timings: describePaint(perf.current),
    });
  }, [
    readoutOn,
    selection,
    displayOfRow,
    styleAt,
    cellAt,
    merges,
    cols,
    rows,
    outsidePrint,
    fontSize,
    fontFamily,
    sheet.name,
    sheetRowsGuess,
    sheetColsGuess,
    layout,
    baseColW,
    baseRowH,
    showGrid,
    colOverrides,
    printArea,
    readoutTick,
  ]);

  const contentW = (headerW + cols.total) * zoomRef.current;
  const contentH = (headerH + rows.total) * zoomRef.current;

  /**
   * The open cell's text, and the workbook's runs for it when it has any — a
   * rich-text cell draws some of its words in a colour of their own, and a
   * cell's own colour says nothing about them.
   */
  const editingText = editing ? (cellAt(editing.row, editing.col)?.text ?? "") : "";
  /**
   * What a run with an `<rPr>` but no colour of its own draws in, matching the
   * painter: the cell's colour is not inherited there (see `paintText`).
   */
  const editorDefaultInk = canvasTheme().foreground;
  const runs: RichRun[] | null = editing
    ? (() => {
        const file =
          layout?.richCells?.find((cell) => cell.row === editing.row && cell.col === editing.col)
            ?.runs ?? null;
        // The reader's own colours are laid over the file's, the same merge the
        // painter reads — otherwise the field draws the file's runs alone and a
        // stretch that was coloured on the sheet goes black the moment the cell
        // is opened.
        const own = textColors?.get(formatKey(sheet.name, editing.row, editing.col));
        if (!own) return file;
        const text = cellAt(editing.row, editing.col)?.text ?? "";
        return textRuns(file, own, text);
      })()
    : null;

  /**
   * What the cell's menu offers: the active cell (a right-click inside a block
   * leaves the block, so this is the cell its commands act on), its note and
   * validation, and the text the search item would use.
   */
  const menuCell = selectionAnchor(selection);
  const menuNote = notesByCell.get(cellKey(sheetColsGuess, menuCell.row, menuCell.col)) ?? null;
  const menuDropdown = dropdownRuleAt(menuCell.row, menuCell.col);
  const menuText = cellAt(menuCell.row, menuCell.col)?.text ?? "";
  const menuNoteShowing = previewNote?.row === menuCell.row && previewNote?.col === menuCell.col;

  return (
    <div className="flex h-full min-h-0 flex-col">
      {bar}

      <div className="relative min-h-0 flex-1 overflow-hidden">
        {/*
          The whole sheet answers a right-click: the trigger is the scroller
          itself, so the menu opens wherever on the grid it was pressed, and the
          colour it carries lands on what was under the pointer.
        */}
        <ContextMenu
          onOpenChange={(open) => {
            // The target belongs to the menu that opened on it, and to nothing
            // after that.
            if (!open) aimMenuAt(null);
          }}
        >
          <ContextMenuTrigger asChild>
            <div
              ref={viewportRef}
              data-sheet-viewport
              tabIndex={0}
              onScroll={handleScroll}
              onClick={handleClick}
              onContextMenu={handleContextMenu}
              onDoubleClick={handleDoubleClick}
              onPointerDownCapture={handlePointerDownCapture}
              onPointerDown={handlePointerDown}
              onPointerMove={handlePointerMove}
              onPointerLeave={handlePointerLeave}
              onKeyDown={handleKeyDown}
              style={hBarHeight ? { marginBottom: -hBarHeight } : undefined}
              className={`absolute inset-0 overflow-auto outline-none [scrollbar-gutter:stable] ${
                splitGeometry ? "split-no-scrollbars" : ""
              }`}
            >
              <div style={{ width: contentW, height: contentH }} />
            </div>
          </ContextMenuTrigger>
          <GridContextMenu
            menuTarget={menuTarget}
            menuNote={menuNote}
            menuDropdown={menuDropdown}
            menuText={menuText}
            menuNoteShowing={menuNoteShowing}
            onCopy={() => void copySelection()}
            onCopyReference={() => void copyText(referenceOf(selection))}
            onToggleNote={() => onPreviewNote?.(menuNoteShowing ? null : menuCell)}
            onPickFromList={() => {
              if (menuDropdown) openValueList(menuDropdown, menuCell.row, menuCell.col, "pointer");
            }}
            onSearchValue={() => onSearchValue?.(menuText)}
            onHideHeader={setHeaderHidden}
          />
        </ContextMenu>

        {/* The cell layer: painted, and never in the way of a pointer. */}
        <canvas ref={baseRef} className="pointer-events-none absolute top-0 left-0" />
        {/* The selection layer, stacked over it. */}
        <canvas ref={overlayRef} className="pointer-events-none absolute top-0 left-0" />

        {/* Excel's two bars per axis: one per column band and one per row band. */}
        {splitBars.map((bar) => (
          <div
            key={bar.key}
            ref={(element) => {
              if (element) splitBarRefs.current.set(bar.key, element);
              else splitBarRefs.current.delete(bar.key);
            }}
            onScroll={scrollSplitBar(bar.key)}
            className={`absolute ${
              bar.axis === "x"
                ? "overflow-x-auto overflow-y-hidden"
                : "overflow-y-auto overflow-x-hidden"
            }`}
            style={bar.style}
          >
            <div
              style={
                bar.axis === "x"
                  ? { width: bar.content, height: 1 }
                  : { height: bar.content, width: 1 }
              }
            />
          </div>
        ))}

        {/* With the tabs on screen the horizontal pair leaves the grid for the
            tab row, where Excel draws it: level with the tabs, the left bar
            ending at the split line and the right one carrying on from there.
            It stops short of the vertical bar's lane, as Excel's does. */}
        {splitBarHost && tabBarLayout && splitBands && splitGeometry
          ? createPortal(
              <>
                {tabBarLayout.left > 0 && (
                  <TabSplitBar
                    band="hLeft"
                    style={{
                      left: 0,
                      width: tabBarLayout.left,
                      top: "50%",
                      height: SPLIT_BAR_SPACE,
                      transform: "translateY(-50%)",
                    }}
                    value={splitBands.hLeft}
                    zoom={zoom}
                    reach={(headerW + cols.total) * (zoom / 100)}
                    pane={tabBarLeftPane}
                    onScroll={scrollTabBand}
                  />
                )}
                {tabBarLayout.width - tabBarRightLeft - SPLIT_BAR_SPACE > 0 && (
                  <TabSplitBar
                    band="hRight"
                    style={{
                      left: tabBarRightLeft,
                      width: tabBarLayout.width - tabBarRightLeft - SPLIT_BAR_SPACE,
                      top: "50%",
                      height: SPLIT_BAR_SPACE,
                      transform: "translateY(-50%)",
                    }}
                    value={splitBands.hRight}
                    zoom={zoom}
                    reach={(headerW + cols.total) * (zoom / 100)}
                    pane={box.width - splitGeometry.x * (zoom / 100)}
                    onScroll={scrollTabBand}
                  />
                )}
              </>,
              splitBarHost,
            )
          : null}

        {/* The split lines themselves: a thin grip on each, which is how Excel
            lets a split be moved after it is made. */}
        {splitGeometry && split && (
          <SplitGrips
            geometry={splitGeometry}
            headerW={headerW}
            headerH={headerH}
            zoom={zoom}
            onDrag={beginSplitDrag}
          />
        )}

        {/*
          The filter buttons. They are React, so they cannot be painted; they
          are moved to their cells by hand in the paint pass and clipped to the
          cell area, so one never floats over a gutter. Only the button itself
          takes a pointer, so the cell underneath still selects.
        */}
        <div
          ref={overlayAreaRef}
          className="pointer-events-none absolute top-0 left-0 overflow-hidden"
        >
          {autoFilter &&
            filterCols.map((col) => {
              // The button sits where Excel draws it — the right edge of a
              // merged title — but everything it says is read from the cell
              // the title's text is actually in, the region's top-left.
              const dataCol = filterDataCol(col);
              return (
                <div
                  key={col}
                  ref={(element) => {
                    if (element) filterSlots.current.set(col, element);
                    else filterSlots.current.delete(col);
                  }}
                  className="pointer-events-none absolute top-0 left-0"
                >
                  <FilterButton
                    path={path}
                    sheet={sheet.name}
                    col={dataCol}
                    firstRow={autoFilter.row + 1}
                    lastRow={autoFilter.row + autoFilter.rows - 1}
                    criteria={filterCriteria}
                    selected={filters.get(dataCol) ?? []}
                    filtered={customFilterCols.has(dataCol)}
                    onApply={(values) => {
                      const next = new Map(filters);
                      if (values && values.length > 0) next.set(dataCol, values);
                      else next.delete(dataCol);
                      void applyFilters(next, autoFilter);
                    }}
                  />
                </div>
              );
            })}

          {/* The file's input prompt, beside the active cell. */}
          {promptInfo && !valueList && (
            <div
              ref={promptRef}
              className="pointer-events-none absolute top-0 left-0 max-w-[260px] rounded-[3px] border border-[#8f8f8f] bg-[#ffffe1] px-2 py-1 text-[11px] leading-[1.3] text-[#333] shadow-sm"
              style={{ display: "none", transformOrigin: "0 0" }}
            >
              {promptInfo.title ? <div className="font-bold">{promptInfo.title}</div> : null}
              {promptInfo.text ? (
                <div className="whitespace-pre-wrap">{promptInfo.text}</div>
              ) : null}
            </div>
          )}
          {editing && (
            <CellEditor
              editorRef={editorRef}
              runs={runs}
              text={editingText}
              defaultInk={editorDefaultInk}
              onClose={closeEditor}
            />
          )}
        </div>

        {/*
          The sheet's shapes and the print-area mark. They sit above the cells
          and below the gutters, in the same coordinate space the cells were
          painted in — which the canvas does not scroll, so this layer is
          translated and scaled with the scroll instead of scrolling. Clipping
          it to the cell area is what keeps a shape anchored at row 0 from
          painting over the column headers.
        */}
        {layout &&
          layoutReady &&
          (shapePanes ?? [null]).map((pane) => (
            <div
              key={pane?.id ?? "all"}
              ref={
                pane
                  ? (el) => {
                      if (el) paneLayers.current.set(pane.id, el);
                      else paneLayers.current.delete(pane.id);
                    }
                  : pageLayerRef
              }
              className="pointer-events-none absolute top-0 left-0 overflow-hidden"
              /*
               * A shape's text names no font of its own in the file, so it renders
               * in whatever it inherits — and this layer is a sibling of the
               * scroller rather than a child of it, so without this declaration it
               * inherits the app's UI font instead of the workbook's. That changes
               * every glyph and, on a line that sits near the box's width, where
               * the line breaks. The scroller that used to hold this layer carried
               * the same three declarations.
               */
              style={{
                fontFamily: fontFamily
                  ? `"${fontFamily}", ${CJK_FALLBACK}, system-ui, sans-serif`
                  : undefined,
                fontSize,
                lineHeight: LINE_HEIGHT,
              }}
            >
              <div
                ref={
                  pane
                    ? (el) => {
                        if (el) paneInners.current.set(pane.id, el);
                        else paneInners.current.delete(pane.id);
                      }
                    : shapesInnerRef
                }
                className="absolute top-0 left-0"
                style={{ transformOrigin: "0 0" }}
              >
                <ShapeLayer
                  shapes={layout.drawings}
                  colX={shapeColX}
                  rowY={shapeRowY}
                  colHidden={shapeColHidden}
                  rowHidden={shapeRowHidden}
                  // The layer is clipped to the sheet's own extent, not to the
                  // scroller. An `<svg>` hides what falls outside it, which is
                  // what keeps a picture wider than the sheet's last column — or
                  // a shape whose cell the parser could only approximate — from
                  // spilling out into the blank area the scroller runs on into;
                  // sized from the scroller, every one of them showed again.
                  width={usedColsTotal}
                  height={usedRowsTotal}
                  path={path}
                  revision={revision}
                  frozenRows={layout.frozenRows ?? 0}
                  frozenCols={layout.frozenCols ?? 0}
                  zoom={zoom / 100}
                  offsets={shapeOffsets}
                  onMoveShape={moveShape}
                  // Null unless the readout is on, so the layer's `memo` still
                  // holds in normal use — the facts change with the selection.
                  // Only the first layer reports them: under a split the rest
                  // are the same sheet drawn again.
                  debug={pane && pane.id !== shapePanes?.[0]?.id ? null : debugFacts}
                />
              </div>
              {/* The print mark is the sheet's, not a pane's, and a split hides it. */}
              {!pane && (
                <div
                  ref={markRef}
                  aria-hidden
                  className="pointer-events-none absolute"
                  style={{
                    display: "none",
                    border: `${PRINT_AREA_LINE}px solid ${PRINT_AREA_INK}`,
                  }}
                />
              )}
            </div>
          ))}

        {resizeGuide && (
          <>
            <div
              className="pointer-events-none fixed z-40 bg-black"
              style={
                resizeGuide.kind === "col"
                  ? {
                      left: resizeGuide.at,
                      top: resizeGuide.top,
                      width: 1,
                      height: resizeGuide.bottom - resizeGuide.top,
                    }
                  : {
                      left: resizeGuide.left,
                      top: resizeGuide.at,
                      width: resizeGuide.right - resizeGuide.left,
                      height: 1,
                    }
              }
            />
            <div
              className="pointer-events-none fixed z-50 border border-black bg-[#ffffe1] px-1.5 py-1 text-[11px] leading-[1.25] whitespace-nowrap text-black"
              style={{ left: resizeGuide.x, top: resizeGuide.y }}
            >
              {resizeGuide.kind === "col"
                ? t("grid.resizeColumnWidth", {
                    chars: pxToChars(resizeGuide.size, digitWidthPx(fontFamily, fontSize)).toFixed(
                      2,
                    ),
                    px: resizeGuide.size,
                  })
                : t("grid.resizeRowHeight", {
                    points: (resizeGuide.size * 0.75).toFixed(2),
                    px: resizeGuide.size,
                  })}
            </div>
          </>
        )}

        {tip && (
          <div
            className="pointer-events-none fixed z-50 max-w-80 border border-border bg-background px-1.5 py-1 text-[11px] break-words whitespace-pre-wrap text-foreground shadow-md"
            style={{ left: tip.x, top: tip.y }}
          >
            {tip.text}
          </div>
        )}

        {noteTip && <NoteTip tip={noteTip} zoom={zoom} fontFamily={fontFamily} />}

        {valueList && (
          <ValueList list={valueList} listRef={valueListRef} onClose={closeValueList} />
        )}
      </div>
    </div>
  );
}
