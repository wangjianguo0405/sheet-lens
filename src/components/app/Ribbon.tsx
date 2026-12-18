import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { ChevronDown, ChevronUp, Redo2, Undo2 } from "lucide-react";
import { useTranslation } from "react-i18next";

import { Button } from "@/components/ui/button";
import { Hint } from "@/components/shared/Hint";
import { FONT_FAMILIES } from "@/components/app/RibbonParts";
import { MiniToolbar } from "@/components/app/MiniToolbar";
import { RibbonData } from "@/components/app/RibbonData";
import { RibbonDraw } from "@/components/app/RibbonDraw";
import { RibbonFormulas } from "@/components/app/RibbonFormulas";
import { RibbonHome } from "@/components/app/RibbonHome";
import { RibbonInsert } from "@/components/app/RibbonInsert";
import { RibbonPageLayout } from "@/components/app/RibbonPageLayout";
import { RibbonReview } from "@/components/app/RibbonReview";
import { RibbonView } from "@/components/app/RibbonView";
import type { Point } from "@/lib/core/geometry";
import type { PageSetup } from "@/lib/data/excel";
import { listFonts } from "@/lib/data/fonts";
import { cn } from "@/lib/ui/utils";
import type {
  FontControls,
  StyleControls,
  UndoControls,
  ViewSwitches,
  ViewZoomControls,
} from "@/components/app/AppControls";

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

interface RibbonProps {
  undo: UndoControls;
  styleControls: StyleControls;
  switches: ViewSwitches;
  viewZoom: ViewZoomControls;
  /** Whether any frozen band is in force, the file's included. */
  frozen: boolean;
  onToggleFreeze: () => void;
  splitOn: boolean;
  onToggleSplit: () => void;
  filterOn: boolean;
  /** Adds a filter over the current region, or takes the one in force away. */
  onToggleFilter: () => void;
  onGroup: (action: "rows" | "cols" | "ungroup") => void;
  /** Opens the search panel, the ribbon's way into it. */
  onFind: () => void;
  /** Opens Go To, the same dialog Ctrl+G brings up. */
  onGoTo: () => void;
  /** Fits the selection to the window, Excel's Zoom to Selection. */
  onZoomToSelection: () => void;
  /** The page setup of the sheet on screen, for the Scale to Fit group. */
  pageSetup: PageSetup | null;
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
 * Each tab's groups live in its own file (`RibbonHome`, `RibbonInsert`, …),
 * the controls themselves in `RibbonParts`, and the floating strip a cell's
 * right-click brings up in `MiniToolbar`; this file owns the tab strip, the
 * fold, the fit, and feeds the groups the reader's current style.
 */
export function Ribbon({
  undo: { canUndo, canRedo, onUndo, onRedo },
  styleControls,
  switches,
  viewZoom,
  frozen,
  onToggleFreeze,
  splitOn,
  onToggleSplit,
  filterOn,
  onToggleFilter,
  onGroup,
  onFind,
  onGoTo,
  onZoomToSelection,
  pageSetup,
  miniToolbar,
  onCloseMiniToolbar,
}: RibbonProps) {
  const { t } = useTranslation();

  const family = styleControls.activeStyle?.family ?? null;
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
  const fontControls: FontControls = { ...styleControls, fonts };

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
            {tab === "home" && (
              <RibbonHome
                styleControls={fontControls}
                filterOn={filterOn}
                onToggleFilter={onToggleFilter}
                onFind={onFind}
                onGoTo={onGoTo}
              />
            )}
            {tab === "insert" && <RibbonInsert />}
            {tab === "draw" && <RibbonDraw />}
            {tab === "pageLayout" && <RibbonPageLayout pageSetup={pageSetup} switches={switches} />}
            {tab === "formulas" && <RibbonFormulas />}
            {tab === "data" && (
              <RibbonData filterOn={filterOn} onToggleFilter={onToggleFilter} onGroup={onGroup} />
            )}
            {tab === "review" && <RibbonReview />}
            {tab === "view" && (
              <RibbonView
                {...switches}
                viewZoom={viewZoom}
                onZoomToSelection={onZoomToSelection}
                frozen={frozen}
                onToggleFreeze={onToggleFreeze}
                splitOn={splitOn}
                onToggleSplit={onToggleSplit}
              />
            )}
          </div>
        )}
      </div>

      {miniToolbar && (
        <MiniToolbar at={miniToolbar} styleControls={fontControls} onClose={onCloseMiniToolbar} />
      )}
    </>
  );
}
