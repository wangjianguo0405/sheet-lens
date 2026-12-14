import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import {
  Activity,
  AlertCircle,
  AlignCenter,
  AlignCenterVertical,
  AlignEndVertical,
  AlignLeft,
  AlignRight,
  AlignStartVertical,
  ArrowDown,
  ArrowDownAZ,
  ArrowDownUp,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  BarChart3,
  BetweenHorizontalStart,
  Bold,
  Bookmark,
  BookMarked,
  BookOpen,
  Calculator,
  CalendarDays,
  ChartSpline,
  ChevronDown,
  ChevronUp,
  CircleDollarSign,
  ClipboardPaste,
  Columns3,
  Copy,
  CopyX,
  Crosshair,
  Eraser,
  File,
  FileSpreadsheet,
  FileText,
  FunctionSquare,
  Funnel,
  Grid2x2Plus,
  Grid2x2X,
  Highlighter,
  Image,
  Italic,
  Languages,
  LassoSelect,
  LayoutGrid,
  LineChart,
  Link2,
  ListMinus,
  ListOrdered,
  ListPlus,
  Lock,
  Maximize,
  Merge,
  MessageSquare,
  MessageSquarePlus,
  MousePointer2,
  MoveHorizontal,
  MoveVertical,
  Omega,
  Paintbrush,
  Palette,
  PanelTop,
  Percent,
  Pen,
  PenTool,
  Plus,
  Printer,
  RectangleHorizontal,
  RefreshCw,
  Redo2,
  RotateCw,
  Rows3,
  Ruler,
  Scaling,
  Scissors,
  Scan,
  Search,
  Settings2,
  Shapes,
  Shield,
  ShieldCheck,
  Sigma,
  SlidersHorizontal,
  Snowflake,
  Sparkles,
  SpellCheck,
  SplitSquareHorizontal,
  SquareArrowDown,
  SquareCheck,
  SquareDashed,
  Strikethrough,
  Superscript,
  Table,
  Table2,
  TableCellsMerge,
  TableProperties,
  Tag,
  TextCursorInput,
  Trash2,
  Type,
  Underline,
  Undo2,
  Ungroup,
  WrapText,
  X,
  Zap,
  ZoomIn,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Button } from "@/components/ui/button";
import { Hint } from "@/components/shared/Hint";
import { DropdownMenuItem, DropdownMenuSeparator } from "@/components/ui/dropdown-menu";
import { stepFontSizePx, type ActiveCellStyle, type CellFormat } from "@/lib/model/formats";
import type { PageSetup } from "@/lib/data/excel";
import type { ViewMode } from "@/lib/core/viewMode";
import type { Point } from "@/lib/core/geometry";
import { listFonts } from "@/lib/data/fonts";
import { cn } from "@/lib/ui/utils";
import {
  FONT_FAMILIES,
  BordersSplit,
  FillColorSplit,
  FontColorSplit,
  FontFamilySelect,
  Group,
  RibbonButton,
  RibbonCheck,
  RibbonCombo,
  RibbonField,
  RibbonIcon,
  RibbonLarge,
  RibbonLargeMenu,
  RibbonLargeSplit,
  RibbonMenuButton,
  RibbonSmall,
  SizeBox,
} from "@/components/app/RibbonParts";
import { MiniToolbar } from "@/components/app/MiniToolbar";

/** Whether the ribbon body is folded away, remembered across sessions. */
const COLLAPSED_KEY = "sheetlens.ribbonCollapsed";

function readCollapsed(): boolean {
  try {
    return localStorage.getItem(COLLAPSED_KEY) === "1";
  } catch {
    return false;
  }
}

function writeCollapsed(collapsed: boolean): void {
  try {
    localStorage.setItem(COLLAPSED_KEY, collapsed ? "1" : "0");
  } catch {
    // A preference that cannot be stored still holds for this session.
  }
}

/** The tabs, in Excel's own order. */
const TABS = [
  { id: "home", label: "ribbon.tabHome" },
  { id: "insert", label: "ribbon.tabInsert" },
  { id: "draw", label: "ribbon.tabDraw" },
  { id: "pageLayout", label: "ribbon.tabPageLayout" },
  { id: "formulas", label: "ribbon.tabFormulas" },
  { id: "data", label: "ribbon.tabData" },
  { id: "review", label: "ribbon.tabReview" },
  { id: "view", label: "ribbon.tabView" },
] as const;

type TabId = (typeof TABS)[number]["id"];

const ZOOMS = [50, 75, 100, 125, 150, 200];

interface RibbonProps {
  /** The session's own edits, taken back and put again; greyed when empty. */
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
  sidebarOpen: boolean;
  onToggleSidebar: () => void;
  sheetTabsOpen: boolean;
  onToggleSheetTabs: () => void;
  /** Shades the selection, or lifts the shading off it when `fill` is null. */
  onMark: (fill: string | null) => void;
  /** What the bucket fills with when it is pressed rather than its caret. */
  markColor: string;
  /** What the font-colour button paints text with, likewise. */
  fontColor: string;
  /** Null is "Automatic": the reader's colour comes off the cell. */
  onFontColor: (color: string | null) => void;
  /** The active cell's style, as the font and alignment groups show it. */
  activeStyle: ActiveCellStyle | null;
  /** Lays a font or alignment choice over the selection; null takes it off. */
  onFormat: (patch: CellFormat | null) => void;
  /** Whether any frozen band is in force, the file's included. */
  frozen: boolean;
  onToggleFreeze: () => void;
  splitOn: boolean;
  onToggleSplit: () => void;
  filterOn: boolean;
  /** Adds a filter over the current region, or takes the one in force away. */
  onToggleFilter: () => void;
  onGroup: (action: "rows" | "cols" | "ungroup") => void;
  /** Whether the cursor's row and column are washed, and the switch for it. */
  focusCell: boolean;
  onToggleFocusCell: () => void;
  /** Opens the search panel, the ribbon's way into it. */
  onFind: () => void;
  /** Opens Go To, the same dialog Ctrl+G brings up. */
  onGoTo: () => void;
  /** Which of Excel's views the sheet is drawn in, and the switch for it. */
  view: ViewMode;
  onView: (view: ViewMode) => void;
  /** The grid's zoom, in percent. */
  zoom: number;
  onZoom: (zoom: number) => void;
  /** Fits the selection to the window, Excel's Zoom to Selection. */
  onZoomToSelection: () => void;
  /** The page setup of the sheet on screen, for the Scale to Fit group. */
  pageSetup: PageSetup | null;
  /**
   * Whether the sheet on screen shows Excel's gridlines and row/column
   * headings. View > Show and Page Layout > Sheet Options are the same two
   * switches, so both groups read and flip these.
   */
  showGrid: boolean;
  onToggleGridLines: () => void;
  showHeadings: boolean;
  onToggleHeadings: () => void;
  /** Where a cell's right-click put the mini toolbar, or null when it is away. */
  miniToolbar: Point | null;
  onCloseMiniToolbar: () => void;
}

/**
 * The ribbon under the file tabs: what can be done to the sheet on screen.
 *
 * Laid out after Excel's own ribbon — the command tabs first, then the active
 * tab's groups, their names under them. The commands this viewer cannot run
 * yet keep their place and are greyed, so the strip reads the same as Excel's
 * and lights up a tile at a time as the commands land.
 *
 * The controls themselves live in `RibbonParts`, and the floating strip a
 * cell's right-click brings up in `MiniToolbar`; this file lays the groups out
 * and feeds them the reader's current style.
 */
export function Ribbon({
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  sidebarOpen,
  onToggleSidebar,
  sheetTabsOpen,
  onToggleSheetTabs,
  onMark,
  markColor,
  fontColor,
  onFontColor,
  activeStyle,
  onFormat,
  frozen,
  onToggleFreeze,
  splitOn,
  onToggleSplit,
  filterOn,
  onToggleFilter,
  onGroup,
  focusCell,
  onToggleFocusCell,
  onFind,
  onGoTo,
  view,
  onView,
  zoom,
  onZoom,
  onZoomToSelection,
  pageSetup,
  showGrid,
  onToggleGridLines,
  showHeadings,
  onToggleHeadings,
  miniToolbar,
  onCloseMiniToolbar,
}: RibbonProps) {
  const { t } = useTranslation();

  const style = activeStyle?.style ?? null;
  const family = activeStyle?.family ?? null;
  const horizontal = style?.horizontal ?? null;
  const vertical = style?.vertical ?? "bottom";
  /**
   * Scale to Fit's three values, as the sheet on screen has them: a width or
   * height is a page count only while fit-to-page is on, and the percentage is
   * the paper scale the file carries.
   */
  const fitPages = (count: number) => t("ribbon.pageCount", { count });
  const widthValue =
    pageSetup?.fitToPage && pageSetup.fitToWidth > 0
      ? fitPages(pageSetup.fitToWidth)
      : t("ribbon.automatic");
  const heightValue =
    pageSetup?.fitToPage && pageSetup.fitToHeight > 0
      ? fitPages(pageSetup.fitToHeight)
      : t("ribbon.automatic");
  const scaleValue = `${pageSetup?.scale ?? 100}%`;
  /**
   * What the machine actually has, asked for once. The built-in list stands
   * until the answer arrives, and for good if there is none.
   */
  const [installedFonts, setInstalledFonts] = useState<string[]>([]);
  useEffect(() => {
    let cancelled = false;
    void listFonts()
      .then((names) => {
        if (!cancelled && names.length > 0) setInstalledFonts(names);
      })
      .catch(() => {
        // Nothing to say: the list below is still a usable one.
      });
    return () => {
      cancelled = true;
    };
  }, []);
  const families = installedFonts.length > 0 ? installedFonts : FONT_FAMILIES;
  const fonts = family && !families.includes(family) ? [family, ...families] : families;

  const [tab, setTab] = useState<TabId>("home");
  const [collapsed, setCollapsed] = useState(readCollapsed);
  const toggleCollapsed = () => {
    setCollapsed((current) => {
      writeCollapsed(!current);
      return !current;
    });
  };
  /** A tab brings the body back, as Excel's does when it is folded away. */
  const openTab = (id: TabId) => {
    setTab(id);
    if (collapsed) {
      setCollapsed(false);
      writeCollapsed(false);
    }
  };

  /**
   * The reference ribbon's fit, in two steps, both only once the band would
   * scroll: tighten the band's own paddings, then take the labels off the
   * small buttons of the rightmost groups, one group at a time, until it
   * fits. Widen the window and every step undoes. A group the band takes the
   * labels from keeps its glyphs, so every command stays in reach.
   */
  const bodyRef = useRef<HTMLDivElement | null>(null);
  /**
   * What the fit decided for one page at one width: tab, band width and the
   * group names. Coming back to the same page applies the same answer instead
   * of measuring again — two measurements around the 1px boundary can hide one
   * group more or less, which read as the strip changing shape on every visit.
   */
  const fitCache = useRef(new Map<string, { tight: boolean; hidden: number }>());
  const fitRef = useRef<() => void>(() => {});
  useLayoutEffect(() => {
    const body = bodyRef.current;
    if (!body) return;
    const fit = () => {
      const groups = Array.from(body.querySelectorAll<HTMLElement>(":scope > [data-ribbon-group]"));
      const overflows = () => body.scrollWidth > body.clientWidth + 1;
      const key = `${tab}|${body.clientWidth}|${groups
        .map((group) => group.getAttribute("aria-label") ?? "")
        .join("|")}`;
      const apply = (tight: boolean, hidden: number) => {
        if (tight) body.setAttribute("data-tight", "");
        else body.removeAttribute("data-tight");
        groups.forEach((group, index) => {
          if (index >= groups.length - hidden) group.setAttribute("data-icons-only", "");
          else group.removeAttribute("data-icons-only");
        });
      };
      const cached = fitCache.current.get(key);
      if (cached) {
        apply(cached.tight, cached.hidden);
        if (cached.hidden >= groups.length || !overflows()) return;
        // The page settled wider than when it was first measured: keep what is
        // hidden and take more labels off until it fits again.
        let hidden = cached.hidden;
        body.setAttribute("data-tight", "");
        while (hidden < groups.length && overflows()) {
          groups[groups.length - 1 - hidden].setAttribute("data-icons-only", "");
          hidden += 1;
        }
        fitCache.current.set(key, { tight: true, hidden });
        return;
      }

      apply(false, 0);
      if (!overflows()) {
        fitCache.current.set(key, { tight: false, hidden: 0 });
        return;
      }
      body.setAttribute("data-tight", "");
      let hidden = 0;
      while (hidden < groups.length && overflows()) {
        groups[groups.length - 1 - hidden].setAttribute("data-icons-only", "");
        hidden += 1;
      }
      fitCache.current.set(key, { tight: true, hidden });
    };
    fitRef.current = fit;
    fit();
    // One pass on the next frame is all the settle the band needs: the faces
    // are loaded by now, and a real layout change is caught by the observers
    // below. Extra timed passes re-decided the groups' labels after a switch,
    // which read as the strip flickering before it settled.
    const frame = requestAnimationFrame(() => fitRef.current());
    return () => cancelAnimationFrame(frame);
  });
  useEffect(() => {
    void document.fonts?.ready.then(() => fitRef.current());
  }, []);
  useEffect(() => {
    const body = bodyRef.current;
    if (!body) return;
    let frame = 0;
    const schedule = () => {
      if (!frame) {
        frame = requestAnimationFrame(() => {
          frame = 0;
          fitRef.current();
        });
      }
    };
    const resize = new ResizeObserver(schedule);
    resize.observe(body);
    // A later reflow — a loaded face, a changed value — can widen the band
    // after the layout pass that laid the groups out, so the text is watched
    // too. Only attributes the fit sets are exempt: it would catch itself.
    const content = new MutationObserver(schedule);
    content.observe(body, { childList: true, subtree: true, characterData: true });
    return () => {
      resize.disconnect();
      content.disconnect();
      if (frame) cancelAnimationFrame(frame);
    };
  }, [collapsed, tab]);

  /** A greyed command: the place it will take, waiting for its command. */
  const tile = (icon: ReactNode, label: string) => (
    <RibbonButton icon={icon} label={label} disabled />
  );

  const home = (
    <>
      <Group label={t("ribbon.clipboard")}>
        <Hint label={t("ribbon.paste")}>
          <Button
            size="sm"
            variant="ghost"
            aria-label={t("ribbon.paste")}
            data-ribbon-large
            disabled
            className="relative flex h-[58px] min-w-[56px] flex-col items-center justify-center gap-1 rounded-[3px] px-2 pb-2.5 text-xs leading-none font-normal"
          >
            <ClipboardPaste className="size-[26px]" />
            <span className="whitespace-nowrap">{t("ribbon.paste")}</span>
            <ChevronDown className="absolute bottom-0 left-1/2 size-3 -translate-x-1/2 opacity-60" />
          </Button>
        </Hint>
        <div className="flex flex-col justify-center gap-0.5">
          <RibbonSmall icon={<Scissors />} label={t("ribbon.cut")} disabled />
          <RibbonSmall icon={<Copy />} label={t("ribbon.copy")} disabled caret />
          <RibbonSmall icon={<Paintbrush />} label={t("ribbon.formatPainter")} disabled />
        </div>
      </Group>

      <Group label={t("ribbon.font")}>
        <div className="flex flex-col gap-0.5">
          <div className="flex items-center gap-0.5">
            <FontFamilySelect
              family={family}
              fonts={fonts}
              onPick={(value) => onFormat({ family: value })}
            />
            <SizeBox sizePx={activeStyle?.sizePx ?? 12} onPick={(sizePx) => onFormat({ sizePx })} />

            <RibbonIcon
              title={t("ribbon.increaseFont")}
              onClick={() => onFormat({ sizePx: stepFontSizePx(activeStyle?.sizePx ?? 12, 1) })}
            >
              <span className="flex items-baseline text-[11px] font-semibold">
                A<ArrowUp className="size-2.5" />
              </span>
            </RibbonIcon>
            <RibbonIcon
              title={t("ribbon.decreaseFont")}
              onClick={() => onFormat({ sizePx: stepFontSizePx(activeStyle?.sizePx ?? 12, -1) })}
            >
              <span className="flex items-baseline text-[11px] font-semibold">
                A<ArrowDown className="size-2.5" />
              </span>
            </RibbonIcon>
          </div>

          <div className="flex items-center gap-0.5">
            <RibbonIcon
              pressed={style?.bold ?? false}
              onClick={() => onFormat({ bold: !(style?.bold ?? false) })}
              title={t("ribbon.bold")}
            >
              <Bold />
            </RibbonIcon>
            <RibbonIcon
              pressed={style?.italic ?? false}
              onClick={() => onFormat({ italic: !(style?.italic ?? false) })}
              title={t("ribbon.italic")}
            >
              <Italic />
            </RibbonIcon>
            <RibbonIcon
              pressed={style?.underline === "single" || style?.underline === "double"}
              onClick={() => onFormat({ underline: style?.underline ? null : "single" })}
              title={t("ribbon.underline")}
            >
              <Underline />
            </RibbonIcon>
            <RibbonIcon
              pressed={style?.strike ?? false}
              onClick={() => onFormat({ strike: !(style?.strike ?? false) })}
              title={t("ribbon.strike")}
            >
              <Strikethrough />
            </RibbonIcon>
            <RibbonIcon title={t("ribbon.superscript")} disabled>
              <Superscript />
            </RibbonIcon>

            <BordersSplit title={t("ribbon.borders")} />
            <FillColorSplit color={markColor} onPick={onMark} />
            <FontColorSplit color={fontColor} onPick={onFontColor} />
          </div>
        </div>
      </Group>

      <Group label={t("ribbon.align")}>
        <div className="flex items-center gap-1">
          <div className="flex flex-col gap-0.5">
            <div className="flex items-center gap-0.5">
              <RibbonIcon
                pressed={vertical === "top"}
                onClick={() => onFormat({ vertical: "top" })}
                title={t("ribbon.alignTop")}
              >
                <AlignStartVertical />
              </RibbonIcon>
              <RibbonIcon
                pressed={vertical === "middle"}
                onClick={() => onFormat({ vertical: "middle" })}
                title={t("ribbon.alignMiddle")}
              >
                <AlignCenterVertical />
              </RibbonIcon>
              <RibbonIcon
                pressed={vertical === "bottom"}
                onClick={() => onFormat({ vertical: "bottom" })}
                title={t("ribbon.alignBottom")}
              >
                <AlignEndVertical />
              </RibbonIcon>
            </div>

            <div className="flex items-center gap-0.5">
              <RibbonIcon
                pressed={horizontal === "left"}
                onClick={() => onFormat({ horizontal: "left" })}
                title={t("ribbon.alignLeft")}
              >
                <AlignLeft />
              </RibbonIcon>
              <RibbonIcon
                pressed={horizontal === "center"}
                onClick={() => onFormat({ horizontal: "center" })}
                title={t("ribbon.alignCenter")}
              >
                <AlignCenter />
              </RibbonIcon>
              <RibbonIcon
                pressed={horizontal === "right"}
                onClick={() => onFormat({ horizontal: "right" })}
                title={t("ribbon.alignRight")}
              >
                <AlignRight />
              </RibbonIcon>
            </div>
          </div>

          <span aria-hidden className="h-[58px] w-px bg-border" />

          <div className="flex flex-col gap-0.5">
            <RibbonButton
              icon={<WrapText />}
              label={t("ribbon.wrap")}
              pressed={style?.wrap ?? false}
              onClick={() => onFormat({ wrap: !(style?.wrap ?? false) })}
            />
            <RibbonMenuButton icon={<TableCellsMerge />} label={t("ribbon.mergeCells")} disabled />
          </div>
        </div>
      </Group>

      <Group label={t("ribbon.number")}>
        <div className="flex flex-col gap-0.5 self-stretch">
          <RibbonCombo
            text={t("ribbon.general")}
            title={t("ribbon.numberFormat")}
            disabled
            className="w-full"
          />
          <div className="flex flex-1 items-center gap-0.5">
            <RibbonMenuButton icon={<CircleDollarSign />} title={t("ribbon.currency")} disabled />
            <RibbonIcon title={t("ribbon.percent")} disabled>
              <Percent />
            </RibbonIcon>
            <RibbonIcon title={t("ribbon.comma")} disabled>
              <span className="text-[11px] font-semibold">,</span>
            </RibbonIcon>
            <span aria-hidden className="mx-0.5 h-5 w-px bg-border" />
            <RibbonIcon title={t("ribbon.decreaseDecimal")} disabled>
              <span className="flex items-center text-[10px] font-semibold tabular-nums">
                <ArrowLeft className="size-2.5" />
                .00
              </span>
            </RibbonIcon>
            <RibbonIcon title={t("ribbon.increaseDecimal")} disabled>
              <span className="flex items-center text-[10px] font-semibold tabular-nums">
                .00
                <ArrowRight className="size-2.5" />
              </span>
            </RibbonIcon>
          </div>
        </div>
      </Group>

      <Group label={t("ribbon.styles")}>
        <div className="flex flex-col gap-0.5">
          <RibbonMenuButton
            icon={<Sparkles />}
            label={t("ribbon.conditionalFormatting")}
            compact
            disabled
          />
          <RibbonMenuButton icon={<Table />} label={t("ribbon.tableStyles")} compact disabled />
          <RibbonMenuButton icon={<LayoutGrid />} label={t("ribbon.cellStyles")} compact disabled />
        </div>
      </Group>

      <Group label={t("ribbon.cells")}>
        <div className="flex flex-col gap-0.5">
          <RibbonMenuButton icon={<Grid2x2Plus />} label={t("ribbon.insert")} compact disabled />
          <RibbonMenuButton icon={<Grid2x2X />} label={t("ribbon.delete")} compact disabled />
          <RibbonMenuButton icon={<Settings2 />} label={t("ribbon.format")} compact disabled />
        </div>
      </Group>

      <Group label={t("ribbon.editing")}>
        <div className="grid gap-0.5">
          <RibbonSmall icon={<Sigma />} label={t("ribbon.autoSum")} caret disabled />
          <RibbonSmall icon={<SquareArrowDown />} label={t("ribbon.fill")} caret disabled />
          <RibbonSmall icon={<Eraser />} label={t("ribbon.clear")} caret disabled />
        </div>

        <RibbonLargeMenu icon={<ArrowDownAZ />} label={t("ribbon.sortFilter")} caret>
          <DropdownMenuItem className="text-xs" icon={<ArrowUp />} disabled>
            {t("ribbon.sortAsc")}
          </DropdownMenuItem>
          <DropdownMenuItem className="text-xs" icon={<ArrowDown />} disabled>
            {t("ribbon.sortDesc")}
          </DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem className="text-xs" icon={<Funnel />} onSelect={onToggleFilter}>
            {filterOn ? t("ribbon.clearFilter") : t("ribbon.filter")}
          </DropdownMenuItem>
        </RibbonLargeMenu>

        <RibbonLargeMenu icon={<Search />} label={t("ribbon.findSelect")} caret>
          <DropdownMenuItem className="text-xs" icon={<Search />} onSelect={onFind}>
            {t("ribbon.find")}
          </DropdownMenuItem>
          <DropdownMenuItem className="text-xs" icon={<Crosshair />} onSelect={onGoTo}>
            {t("ribbon.goTo")}
          </DropdownMenuItem>
        </RibbonLargeMenu>
      </Group>
    </>
  );

  const insert = (
    <>
      <Group label={t("ribbon.table")}>
        <RibbonLarge icon={<Table2 />} label={t("ribbon.pivotTable")} disabled />
        <RibbonLarge icon={<TableProperties />} label={t("ribbon.pivotTableEdit")} disabled />
        <RibbonLarge icon={<Table />} label={t("ribbon.table")} disabled />
      </Group>
      <Group label={t("ribbon.illustrations")}>
        <RibbonLarge icon={<Image />} label={t("ribbon.picture")} disabled />
        <div className="flex flex-col gap-0.5 self-start pt-0.5">
          <RibbonMenuButton icon={<Shapes />} label={t("ribbon.shapes")} compact disabled />
          <RibbonMenuButton icon={<Sparkles />} label={t("ribbon.icons")} compact disabled />
          <RibbonMenuButton icon={<Scan />} label={t("ribbon.screenshot")} compact disabled />
        </div>
      </Group>
      <Group label={t("ribbon.checkbox")}>
        <RibbonLarge icon={<SquareCheck />} label={t("ribbon.checkbox")} disabled />
      </Group>
      <Group label={t("ribbon.charts")}>
        <RibbonLarge icon={<BarChart3 />} label={t("ribbon.recommendedCharts")} disabled />
        <RibbonLarge icon={<ChartSpline />} label={t("ribbon.pivotChart")} disabled />
      </Group>
      <Group label={t("ribbon.sparklines")}>
        <RibbonLarge icon={<Activity />} label={t("ribbon.sparklines")} disabled />
      </Group>
      <Group label={t("ribbon.filterTools")}>
        <RibbonLarge icon={<SlidersHorizontal />} label={t("ribbon.slicer")} disabled />
        <RibbonLarge icon={<CalendarDays />} label={t("ribbon.timeline")} disabled />
      </Group>
      <Group label={t("ribbon.links")}>
        <RibbonLarge icon={<Link2 />} label={t("ribbon.hyperlink")} disabled />
      </Group>
      <Group label={t("ribbon.comments")}>
        <RibbonLarge icon={<MessageSquarePlus />} label={t("ribbon.newComment")} disabled />
      </Group>
      <Group label={t("ribbon.textTools")}>
        <RibbonLarge icon={<Type />} label={t("ribbon.textBox")} disabled />
        <RibbonLarge icon={<PanelTop />} label={t("ribbon.headerFooter")} disabled />
        <RibbonLarge icon={<TextCursorInput />} label={t("ribbon.wordArt")} disabled />
      </Group>
      <Group label={t("ribbon.symbols")}>
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.equation")} disabled />
        <RibbonLarge icon={<Omega />} label={t("ribbon.symbol")} disabled />
      </Group>
    </>
  );

  const drawTab = (
    <>
      <Group label={t("ribbon.drawTools")}>
        <RibbonLarge icon={<Pen />} label={t("ribbon.pen")} disabled />
        <RibbonLarge icon={<Eraser />} label={t("ribbon.eraser")} disabled />
        <RibbonLarge icon={<LassoSelect />} label={t("ribbon.lasso")} disabled />
      </Group>
      <Group label={t("ribbon.selectGroup")}>
        {tile(<MousePointer2 />, t("ribbon.selectObjects"))}
      </Group>
      <Group label={t("ribbon.pens")}>
        <RibbonLarge icon={<Highlighter />} label={t("ribbon.highlighter")} disabled />
        <RibbonLarge icon={<PenTool />} label={t("ribbon.inkPen")} disabled />
      </Group>
      <Group label={t("ribbon.convert")}>
        {tile(<Shapes />, t("ribbon.inkToShape"))}
        {tile(<FunctionSquare />, t("ribbon.inkToMath"))}
      </Group>
      <Group label={t("ribbon.inkActions")}>
        {tile(<Trash2 />, t("ribbon.clearInk"))}
        {tile(<X />, t("ribbon.exitDrawing"))}
      </Group>
    </>
  );

  const pageLayout = (
    <>
      <Group label={t("ribbon.themes")}>
        <RibbonLarge icon={<Palette />} label={t("ribbon.theme")} disabled />
        <RibbonLarge icon={<Paintbrush />} label={t("ribbon.themeColors")} disabled />
        <RibbonLarge icon={<Type />} label={t("ribbon.themeFonts")} disabled />
      </Group>
      <Group label={t("ribbon.pageSetup")}>
        <RibbonLarge icon={<Ruler />} label={t("ribbon.margins")} disabled />
        <RibbonLarge icon={<RectangleHorizontal />} label={t("ribbon.orientation")} disabled />
        <RibbonLarge icon={<File />} label={t("ribbon.paperSize")} disabled />
        <RibbonLarge icon={<Printer />} label={t("ribbon.printArea")} disabled />
        <RibbonLarge icon={<BetweenHorizontalStart />} label={t("ribbon.breaks")} disabled />
        <RibbonLarge icon={<ListOrdered />} label={t("ribbon.printTitles")} disabled />
      </Group>
      <Group label={t("ribbon.scaleToFit")}>
        <div className="grid grid-cols-[1rem_auto_auto] items-center gap-x-1.5 gap-y-0.5">
          <RibbonField icon={<MoveHorizontal />} label={t("ribbon.width")} value={widthValue} />
          <RibbonField icon={<MoveVertical />} label={t("ribbon.height")} value={heightValue} />
          <RibbonField
            icon={<Scaling />}
            label={t("ribbon.scalePercent")}
            value={scaleValue}
            spinner
          />
        </div>
      </Group>
      <Group label={t("ribbon.sheetOptions")}>
        <div className="flex items-stretch gap-2">
          <div className="flex flex-col items-start gap-1">
            <span className="text-[10px] leading-none text-muted-foreground/80">
              {t("ribbon.gridlines")}
            </span>
            <RibbonCheck
              label={t("ribbon.checkView")}
              checked={showGrid}
              onClick={onToggleGridLines}
            />
            <RibbonCheck label={t("ribbon.checkPrint")} />
          </div>
          <div className="w-px bg-border" />
          <div className="flex flex-col items-start gap-1">
            <span className="text-[10px] leading-none text-muted-foreground/80">
              {t("ribbon.headings")}
            </span>
            <RibbonCheck
              label={t("ribbon.checkView")}
              checked={showHeadings}
              onClick={onToggleHeadings}
            />
            <RibbonCheck label={t("ribbon.checkPrint")} />
          </div>
        </div>
      </Group>
    </>
  );

  const formulas = (
    <>
      <Group label={t("ribbon.functionLibrary")}>
        <RibbonLarge icon={<Sigma />} label={t("ribbon.autoSum")} disabled />
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.insertFunction")} disabled />
        <RibbonLarge icon={<BookMarked />} label={t("ribbon.recentFunctions")} disabled />
      </Group>
      <Group label={t("ribbon.definedNames")}>
        <RibbonLarge icon={<Bookmark />} label={t("ribbon.nameManager")} disabled />
        <RibbonLarge icon={<Tag />} label={t("ribbon.defineName")} disabled />
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.useInFormula")} disabled />
      </Group>
      <Group label={t("ribbon.formulaAuditing")}>
        <RibbonLarge icon={<ArrowUp />} label={t("ribbon.tracePrecedents")} disabled />
        <RibbonLarge icon={<ArrowDown />} label={t("ribbon.traceDependents")} disabled />
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.showFormulas")} disabled />
        <RibbonLarge icon={<AlertCircle />} label={t("ribbon.errorChecking")} disabled />
      </Group>
      <Group label={t("ribbon.calculation")}>
        <RibbonLarge icon={<Calculator />} label={t("ribbon.calculationOptions")} disabled />
        <RibbonLarge icon={<RefreshCw />} label={t("ribbon.calculateNow")} disabled />
      </Group>
    </>
  );

  const data = (
    <>
      <Group label={t("ribbon.pivotTable")}>
        <RibbonLarge icon={<Table2 />} label={t("ribbon.pivotTable")} disabled />
        <RibbonLarge icon={<RefreshCw />} label={t("ribbon.refresh")} disabled />
      </Group>
      <Group label={t("ribbon.getData")}>
        <RibbonLarge icon={<FileText />} label={t("ribbon.fromText")} disabled />
        <RibbonLarge icon={<Merge />} label={t("ribbon.mergeWorkbooks")} disabled />
        <RibbonLarge icon={<RefreshCw />} label={t("ribbon.refreshAll")} disabled />
        <RibbonLarge icon={<Link2 />} label={t("ribbon.queriesConnections")} disabled />
      </Group>
      <Group label={t("ribbon.sortFilter")}>
        <RibbonLarge icon={<ArrowDownUp />} label={t("ribbon.sort")} disabled />
        <RibbonLarge
          icon={<Funnel />}
          label={filterOn ? t("ribbon.clearFilter") : t("ribbon.filter")}
          pressed={filterOn}
          onClick={onToggleFilter}
        />
        <RibbonLarge icon={<Eraser />} label={t("ribbon.clear")} disabled />
        <RibbonLarge icon={<RotateCw />} label={t("ribbon.reapply")} disabled />
        <RibbonLarge icon={<SlidersHorizontal />} label={t("ribbon.advanced")} disabled />
      </Group>
      <Group label={t("ribbon.dataTools")}>
        <RibbonLarge icon={<SplitSquareHorizontal />} label={t("ribbon.textToColumns")} disabled />
        <RibbonLarge icon={<Zap />} label={t("ribbon.flashFill")} disabled />
        <RibbonLarge icon={<CopyX />} label={t("ribbon.removeDuplicates")} disabled />
        <RibbonLarge icon={<ShieldCheck />} label={t("ribbon.dataValidation")} disabled />
        <RibbonLarge icon={<Calculator />} label={t("ribbon.consolidate")} disabled />
        <RibbonLarge icon={<LineChart />} label={t("ribbon.whatIf")} disabled />
      </Group>
      <Group label={t("ribbon.outline")}>
        <RibbonLargeMenu icon={<Grid2x2Plus />} label={t("ribbon.group")} caret>
          <DropdownMenuItem className="text-xs" icon={<Rows3 />} onSelect={() => onGroup("rows")}>
            {t("ribbon.groupRows")}
          </DropdownMenuItem>
          <DropdownMenuItem
            className="text-xs"
            icon={<Columns3 />}
            onSelect={() => onGroup("cols")}
          >
            {t("ribbon.groupCols")}
          </DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem
            className="text-xs"
            icon={<Ungroup />}
            onSelect={() => onGroup("ungroup")}
          >
            {t("ribbon.ungroup")}
          </DropdownMenuItem>
        </RibbonLargeMenu>
        <RibbonLargeSplit
          icon={<Grid2x2X />}
          label={t("ribbon.ungroup")}
          onClick={() => onGroup("ungroup")}
        >
          <DropdownMenuItem
            className="text-xs"
            icon={<Ungroup />}
            onSelect={() => onGroup("ungroup")}
          >
            {t("ribbon.ungroup")}
          </DropdownMenuItem>
          <DropdownMenuItem className="text-xs" icon={<Eraser />} disabled>
            {t("ribbon.clearOutline")}
          </DropdownMenuItem>
        </RibbonLargeSplit>
        <RibbonLarge icon={<Sigma />} label={t("ribbon.subtotal")} disabled />
        <div className="w-px self-stretch bg-border" />
        <div className="flex flex-col justify-center gap-0.5">
          <RibbonSmall icon={<ListPlus />} label={t("ribbon.showDetail")} disabled />
          <RibbonSmall icon={<ListMinus />} label={t("ribbon.hideDetail")} disabled />
        </div>
      </Group>
    </>
  );

  const review = (
    <>
      <Group label={t("ribbon.proofing")}>
        <RibbonLarge icon={<SpellCheck />} label={t("ribbon.spelling")} disabled />
        <RibbonLarge icon={<BookOpen />} label={t("ribbon.thesaurus")} disabled />
        <RibbonLarge icon={<FileSpreadsheet />} label={t("ribbon.workbookStats")} disabled />
      </Group>
      <Group label={t("ribbon.comments")}>
        <RibbonLarge icon={<MessageSquarePlus />} label={t("ribbon.newComment")} disabled />
        <RibbonLarge icon={<MessageSquare />} label={t("ribbon.showComments")} disabled />
      </Group>
      <Group label={t("ribbon.protect")}>
        <RibbonLarge icon={<Lock />} label={t("ribbon.protectSheet")} disabled />
        <RibbonLarge icon={<Shield />} label={t("ribbon.protectWorkbook")} disabled />
      </Group>
      <Group label={t("ribbon.language")}>
        <RibbonLarge icon={<Languages />} label={t("ribbon.translate")} disabled />
      </Group>
    </>
  );

  const viewTab = (
    <>
      <Group label={t("ribbon.workbookViews")}>
        <RibbonLarge
          icon={<LayoutGrid />}
          label={t("ribbon.normalView")}
          pressed={view === "normal"}
          onClick={() => onView("normal")}
        />
        <RibbonLarge
          icon={<SquareDashed />}
          label={t("ribbon.pageBreakView")}
          pressed={view === "pageBreak"}
          onClick={() => onView("pageBreak")}
        />
        <RibbonLarge icon={<File />} label={t("ribbon.pageLayoutView")} disabled />
      </Group>
      <Group label={t("ribbon.show")}>
        <div className="grid grid-cols-2 gap-x-4 gap-y-1">
          <RibbonCheck label={t("ribbon.ruler")} />
          <RibbonCheck
            label={t("ribbon.headings")}
            checked={showHeadings}
            onClick={onToggleHeadings}
          />
          <RibbonCheck
            label={t("ribbon.gridlines")}
            checked={showGrid}
            onClick={onToggleGridLines}
          />
          <RibbonCheck
            label={t("ribbon.focusCellShort")}
            checked={focusCell}
            onClick={onToggleFocusCell}
          />
          <RibbonCheck label={t("ribbon.formulaBar")} checked />
          <RibbonCheck
            label={t("ribbon.sidebar")}
            checked={sidebarOpen}
            onClick={onToggleSidebar}
          />
          <RibbonCheck
            label={t("ribbon.sheetTabs")}
            checked={sheetTabsOpen}
            onClick={onToggleSheetTabs}
          />
        </div>
      </Group>
      <Group label={t("ribbon.zoomGroup")}>
        <RibbonLargeMenu
          icon={<ZoomIn />}
          label={t("ribbon.zoomGroup")}
          title={`${t("ribbon.zoomGroup")} ${Math.round(zoom)}%`}
          caret
        >
          {ZOOMS.map((value) => (
            <DropdownMenuItem key={value} className="text-xs" onSelect={() => onZoom(value)}>
              {value}%
            </DropdownMenuItem>
          ))}
        </RibbonLargeMenu>
        <RibbonLarge icon={<Percent />} label={t("ribbon.zoom100")} onClick={() => onZoom(100)} />
        <RibbonLarge
          icon={<Maximize />}
          label={t("ribbon.zoomToSelection")}
          onClick={onZoomToSelection}
        />
      </Group>
      <Group label={t("ribbon.window")}>
        <RibbonLarge
          icon={<Snowflake />}
          label={t("ribbon.freezePanes")}
          pressed={frozen}
          onClick={onToggleFreeze}
        />
        <RibbonLarge
          icon={<SplitSquareHorizontal />}
          label={t("ribbon.splitPanes")}
          pressed={splitOn}
          onClick={onToggleSplit}
        />
        <RibbonLarge icon={<Plus />} label={t("ribbon.newWindow")} disabled />
        <RibbonLarge icon={<LayoutGrid />} label={t("ribbon.arrangeAll")} disabled />
        <RibbonLarge icon={<Columns3 />} label={t("ribbon.viewSideBySide")} disabled />
      </Group>
    </>
  );

  return (
    <>
      <div data-ribbon className="flex shrink-0 flex-col bg-muted px-2 pb-2">
        <div className="flex items-stretch gap-0.5 pt-0.5">
          {/* Excel keeps undo and redo on its quick-access bar, ahead of the
              tabs; here they lead the tab row. Nothing is written to the file. */}
          <div className="flex shrink-0 items-center gap-0.5 border-r border-border pr-1">
            <Hint label={t("toolbar.undo")}>
              <Button
                size="sm"
                variant="ghost"
                className="h-6 w-6 rounded-[3px] p-0"
                aria-label={t("toolbar.undo")}
                disabled={!canUndo}
                onClick={onUndo}
              >
                <Undo2 className="size-3.5" />
              </Button>
            </Hint>
            <Hint label={t("toolbar.redo")}>
              <Button
                size="sm"
                variant="ghost"
                className="h-6 w-6 rounded-[3px] p-0"
                aria-label={t("toolbar.redo")}
                disabled={!canRedo}
                onClick={onRedo}
              >
                <Redo2 className="size-3.5" />
              </Button>
            </Hint>
          </div>

          <div role="tablist" className="flex items-stretch">
            {TABS.map(({ id, label }) => (
              <button
                key={id}
                type="button"
                role="tab"
                aria-selected={tab === id}
                onClick={() => openTab(id)}
                className={cn(
                  "relative px-2.5 text-[13px] font-semibold whitespace-nowrap text-muted-foreground hover:text-foreground",
                  tab === id && "text-foreground",
                  "after:absolute after:inset-x-1.5 after:bottom-0 after:h-[2px] after:rounded-full",
                  tab === id ? "after:bg-primary" : "after:bg-transparent",
                )}
              >
                {t(label)}
              </button>
            ))}
          </div>

          <div className="ml-auto flex items-center pl-1">
            <Hint label={t(collapsed ? "ribbon.expandRibbon" : "ribbon.collapseRibbon")}>
              <Button
                size="sm"
                variant="ghost"
                className="h-6 w-6 rounded-[3px] p-0"
                aria-label={t(collapsed ? "ribbon.expandRibbon" : "ribbon.collapseRibbon")}
                onClick={toggleCollapsed}
              >
                {collapsed ? (
                  <ChevronDown className="size-3.5" />
                ) : (
                  <ChevronUp className="size-3.5" />
                )}
              </Button>
            </Hint>
          </div>
        </div>

        {collapsed ? null : (
          <div
            ref={bodyRef}
            data-ribbon-body
            className="mt-1 flex h-[104px] items-stretch gap-0.5 overflow-x-auto rounded-lg border border-border/60 bg-background px-3 py-1 shadow-sm"
          >
            {tab === "home" && home}
            {tab === "insert" && insert}
            {tab === "draw" && drawTab}
            {tab === "pageLayout" && pageLayout}
            {tab === "formulas" && formulas}
            {tab === "data" && data}
            {tab === "review" && review}
            {tab === "view" && viewTab}
          </div>
        )}
      </div>

      {miniToolbar && (
        <MiniToolbar
          at={miniToolbar}
          activeStyle={activeStyle}
          fonts={fonts}
          onFormat={onFormat}
          markColor={markColor}
          onMark={onMark}
          fontColor={fontColor}
          onFontColor={onFontColor}
          onClose={onCloseMiniToolbar}
        />
      )}
    </>
  );
}
