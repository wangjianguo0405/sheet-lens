import type { ReactNode } from "react";

import type { Point } from "@/lib/core/geometry";
import type { Freeze } from "@/lib/core/gridSplit";
import type { Cell, CellPos, PageSetup, SheetHyperlink, SheetInfo } from "@/lib/data/excel";
import type {
  ActiveCellStyle,
  CharRange,
  FilterCount,
  FilterPane,
  Formats,
  TextColors,
} from "@/lib/model/formats";
import type { Marks } from "@/lib/model/marks";
import type { SessionOutline } from "@/lib/model/outline";
import type { Selection } from "@/lib/model/selection";
import type { SheetViews } from "@/lib/model/sheetView";

/** The heading a context menu was opened on, or none when it was a cell. */
export type MenuTarget = { kind: "row"; index: number } | { kind: "col"; index: number } | null;

/** Excel's input prompt for the active cell, from the file's validation rule. */
export interface PromptInfo {
  row: number;
  col: number;
  title: string;
  text: string;
}

export interface GridProps {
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
   * A cell with a hyperlink was clicked. Excel follows the link on a plain
   * click, so the app jumps to the place it names or hands an outside address
   * to the system.
   */
  onHyperlink?: (link: SheetHyperlink) => void;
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
