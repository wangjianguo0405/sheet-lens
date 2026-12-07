import { useCallback, useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import { ChevronLeft, ChevronRight, Ellipsis } from "lucide-react";
import { useTranslation } from "react-i18next";

import { Hint } from "@/components/shared/Hint";
import type { UnhideAnchor } from "@/components/dialogs/UnhideDialog";
import type { SheetInfo } from "@/lib/data/excel";
import type { Point } from "@/lib/core/geometry";
import { cn } from "@/lib/ui/utils";
import { DRAG_SLOP, type TabDrag } from "@/components/app/SheetTabsShared";
import { SheetTab } from "@/components/app/SheetTab";
import { SheetListMenu, TabColorMenu } from "@/components/app/SheetTabsMenus";

interface SheetTabsProps {
  /** The sheets the strip draws: the workbook's own order, less the hidden. */
  sheets: SheetInfo[];
  active: string;
  onSelect: (name: string) => void;
  /**
   * A click on a tab, with the modifiers that make it a group: Ctrl adds or
   * removes one sheet, Shift takes the run from the anchor to this one.
   */
  onTabClick: (name: string, mods: { ctrl: boolean; shift: boolean }) => void;
  /**
   * The sheets grouped with the active one. The active sheet is always in it;
   * what the group is for is acting on several tabs at once.
   */
  selected: Set<string>;
  /**
   * The colours the reader has given the tabs, by sheet name, over the ones the
   * workbook sets. They are the app's own, like the review marks: nothing is
   * written back, and a colour lasts as long as the tab holding it.
   */
  colors: Map<string, string>;
  /** Sets one sheet's tab colour, or takes the reader's off it when null. */
  onColor: (sheet: string, color: string | null) => void;
  /** Takes a sheet off the strip, for as long as the workbook is open. */
  onHide: (sheet: string) => void;
  /**
   * Opens the dialog that offers the hidden sheets back, told where this menu
   * stood so the dialog can take its place.
   */
  onUnhide: (at: UnhideAnchor | null) => void;
  /** How many sheets are off the strip, which is what Unhide has to offer. */
  hiddenCount: number;
  /**
   * A tab dragged to another place in the strip: both are indices into
   * `sheets`, which is what is on the strip and not the workbook's own list —
   * the hidden sheets are not there to be dragged past.
   */
  onReorder: (from: number, to: number) => void;
  /** Drawn at the right end of the row: the sheet's own scrollbar. */
  trailing?: ReactNode;
  /**
   * Where the split line lies, in pixels from the row's left edge, when the
   * sheet is split. The row is where Excel draws a split's horizontal bars, so
   * the tabs have to leave them the ground up to that line.
   */
  splitX?: number | null;
}

/**
 * Excel's sheet strip along the bottom of the sheet area: two arrows to walk
 * the tabs, and the tabs themselves. What sits at the right end is the sheet's
 * scrollbar, not this row's — see `SheetScrollBar`.
 *
 * The arrows move the tabs, not the selection, which is what they do in Excel:
 * stepping the active sheet is Ctrl+PageUp/PageDown, and that scrolls the
 * strip by itself when it has to. The strip keeps its own scrollbar hidden —
 * a press on the tabs is a press on a sheet, and a bar there would be read as
 * the sheet's.
 *
 * The tabs, their name fields and the two menus live in `SheetTab` and
 * `SheetTabsMenus`; this file owns the strip's scroll, its drag and the row
 * those pieces sit in.
 */
export function SheetTabs({
  sheets,
  active,
  onSelect,
  onTabClick,
  selected,
  colors,
  onColor,
  onHide,
  onUnhide,
  hiddenCount,
  onReorder,
  trailing,
  splitX = null,
}: SheetTabsProps) {
  const { t } = useTranslation();
  const strip = useRef<HTMLDivElement>(null);
  /** How far into the row the strip starts: the left arrows' width. */
  const [stripLeft, setStripLeft] = useState(0);
  /** The "…" at each end, measured so they are not counted as tabs that fit. */
  const moreLeft = useRef<HTMLButtonElement>(null);
  const moreRight = useRef<HTMLButtonElement>(null);
  /** Where the tabs are scrolled to, which decides what the arrows can do. */
  const [bar, setBar] = useState({ left: 0, view: 0, total: 0, more: 0 });
  /** The tab a press is holding, where it started, where the pointer is now,
   * and the gap it is over. */
  const drag = useRef<TabDrag | null>(null);
  const [dragged, setDragged] = useState<string | null>(null);
  /** The gap a drop would land in, and where to draw the line that says so. */
  const [drop, setDrop] = useState<{ gap: number; x: number } | null>(null);

  /**
   * The tab whose name is open over it. A sheet's name belongs to the file, so
   * this is the same field a double-clicked cell opens — one to read and copy
   * from, not one to change.
   */
  const [editing, setEditing] = useState<string | null>(null);
  const editorRef = useRef<HTMLDivElement>(null);
  /**
   * The tab a right-click was made on, and where on it — the menu that opens
   * from there is drawn once for the whole strip rather than once per tab, so
   * this is what says which tab it belongs to and where to put it.
   */
  const [menu, setMenu] = useState<({ sheet: string } & Point) | null>(null);
  /**
   * Where a right-click on the tab arrows was made, since the sheet list opens
   * from the press rather than from the arrow's own box — the same footing the
   * tab's colour menu takes, and the reason both are dropdowns: a context menu
   * may not choose the side it opens on.
   */
  const [listMenu, setListMenu] = useState<Point | null>(null);
  /**
   * The sheet list's own filter. A workbook of this size can carry more tabs
   * than the list holds at once — the list is the way to reach one without
   * walking the arrows, so it has to be searchable for the same reason the
   * sidebar's list is: typing a name is how you find it.
   */
  const [listFilter, setListFilter] = useState("");
  const listInput = useRef<HTMLInputElement>(null);
  /** The tab's own menu, measured to place the dialog Unhide opens. */
  const tabMenu = useRef<HTMLDivElement>(null);

  /**
   * The filter takes the focus the list would give its first row — opened any
   * other way, the first keystroke would walk the rows instead of typing into
   * the field. A tick late because the menu focuses itself once it is mounted,
   * and its content does not expose the autofocus hook that would have run
   * first.
   */
  useEffect(() => {
    if (!listMenu) return;
    const id = window.setTimeout(() => listInput.current?.focus(), 0);
    return () => window.clearTimeout(id);
  }, [listMenu]);

  const sync = useCallback(() => {
    const node = strip.current;
    if (!node) return;
    setBar({
      left: node.scrollLeft,
      view: node.clientWidth,
      total: node.scrollWidth,
      // The dots are laid out beside the strip, so they are width the tabs
      // cannot use. Counting them back here is what keeps them from promising
      // themselves room to exist: without it, tabs that fit perfectly well on
      // their own would count as overflowing for as long as the dots were up.
      more: (moreLeft.current?.offsetWidth ?? 0) + (moreRight.current?.offsetWidth ?? 0),
    });
  }, []);

  useEffect(() => {
    const el = strip.current;
    if (!el) return;
    const observer = new ResizeObserver(sync);
    observer.observe(el);
    sync();
    return () => observer.disconnect();
  }, [sync]);

  // Another workbook brings tabs of other widths, and the strip's own box does
  // not change when it does — so the observer above never hears about it.
  useEffect(sync, [sheets, sync]);

  /**
   * A sheet the user never saw is a sheet they did not pick, so a switch from
   * elsewhere — Ctrl+PageDown, a search hit, Go To — scrolls its tab into view.
   */
  useEffect(() => {
    const tab = strip.current?.querySelector<HTMLElement>(`[data-sheet="${CSS.escape(active)}"]`);
    tab?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [active, sheets]);

  /** It belongs to a tab on a strip, and goes when that strip's tabs do. */
  useEffect(() => {
    setEditing(null);
  }, [sheets, active]);

  /**
   * Focused as it opens, with the caret at the end of the name — the footing a
   * double-clicked cell's field starts on, so Ctrl+A reads the whole name from
   * there.
   */
  useEffect(() => {
    const el = editorRef.current;
    if (!editing || !el) return;
    el.focus({ preventScroll: true });
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(false);
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
  }, [editing]);

  /**
   * And nothing may change it, so that what is read is what the workbook holds.
   * The two are a pair because neither is enough alone: a native `beforeinput`
   * listener refuses every edit the browser proposes, and the observer puts
   * back whatever got in without proposing one — a context menu's Paste makes
   * its edit through `execCommand`, which fires no such event.
   */
  useEffect(() => {
    const el = editorRef.current;
    if (!editing || !el) return;
    const refuse = (event: Event) => event.preventDefault();
    el.addEventListener("beforeinput", refuse);
    const asRead = el.innerHTML;
    const observer = new MutationObserver(() => {
      if (el.innerHTML !== asRead) el.innerHTML = asRead;
    });
    observer.observe(el, { childList: true, characterData: true, subtree: true });
    return () => {
      el.removeEventListener("beforeinput", refuse);
      observer.disconnect();
    };
  }, [editing]);

  /**
   * The name owns the keyboard while it is open, and takes it in the capture
   * phase so that nothing behind it is answering the same press — Ctrl+A would
   * otherwise reach the sheet and select every cell in it while the tab's own
   * name sat there unselected. Selecting the text here rather than leaving it
   * to the browser is what makes that hold whether or not the field happens to
   * be the thing holding the focus.
   *
   * Escape and Enter put it away, as they do on a cell's field.
   */
  useEffect(() => {
    if (!editing) return;
    const onKeyDown = (event: KeyboardEvent) => {
      const field = editorRef.current;
      if (!field) return;
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "a") {
        event.preventDefault();
        event.stopPropagation();
        field.focus({ preventScroll: true });
        const range = document.createRange();
        range.selectNodeContents(field);
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(range);
        return;
      }
      if (event.key === "Escape" || event.key === "Enter") {
        event.preventDefault();
        event.stopPropagation();
        setEditing(null);
      }
    };
    window.addEventListener("keydown", onKeyDown, true);
    return () => window.removeEventListener("keydown", onKeyDown, true);
  }, [editing]);

  /** A press anywhere else puts it away, the way leaving a cell does in Excel. */
  useEffect(() => {
    if (!editing) return;
    const onDown = (event: PointerEvent) => {
      if (!editorRef.current?.contains(event.target as Node)) setEditing(null);
    };
    document.addEventListener("pointerdown", onDown, true);
    return () => document.removeEventListener("pointerdown", onDown, true);
  }, [editing]);

  /**
   * Where a drop would land: the gap between two tabs, and where that gap sits
   * in the strip's own scroll coordinates so the marker can be drawn on it.
   *
   * A gap is *before* the first tab whose middle is still to the right of the
   * pointer, which is the rule the strip uses anywhere a pointer picks a place.
   * The last gap is past the final tab.
   */
  const gapAt = useCallback((clientX: number) => {
    const el = strip.current;
    if (!el) return null;
    const tabs = [...el.querySelectorAll<HTMLElement>("[data-sheet]")];
    let gap = tabs.length;
    for (let i = 0; i < tabs.length; i += 1) {
      const rect = tabs[i].getBoundingClientRect();
      if (clientX < rect.left + rect.width / 2) {
        gap = i;
        break;
      }
    }
    const box = el.getBoundingClientRect();
    const edge = tabs[gap]
      ? tabs[gap].getBoundingClientRect().left
      : tabs.length > 0
        ? tabs[tabs.length - 1].getBoundingClientRect().right
        : box.left;
    return { gap, x: edge - box.left + el.scrollLeft };
  }, []);

  /**
   * A press on a tab, held until it moves, then carried to a gap and dropped
   * there — Excel's own gesture for a sheet tab, which is the one place in a
   * workbook where the strip's order is the reader's to set.
   *
   * The strip does not reorder under the pointer: the tabs stay where they are
   * and a line marks the gap the sheet would land in, so the drop can be called
   * off by letting go somewhere else. The order it leaves is the reader's while
   * the workbook is open, and nothing is written back.
   *
   * The listeners live on the window, not on the tab: a drag leaves the tab
   * immediately, and the pointer has to keep being read over its neighbours —
   * which are the gaps it is choosing between.
   */
  useEffect(() => {
    /** How close to an end the pointer has to be for the strip to keep moving,
     * and how far it moves each frame with the pointer held right against it. */
    const EDGE = 32;
    const STEP = 16;
    let frame = 0;

    /**
     * Scrolls the strip while the pointer is held against either end, so a sheet
     * can be dragged past the tabs that are on screen — without it the drag
     * stops at the last tab in sight, and the ones scrolled away cannot be
     * reached at all. The gap under the pointer is re-read as the tabs move, so
     * the marker lands where the sheet would actually drop.
     */
    const tick = () => {
      frame = 0;
      const held = drag.current;
      const el = strip.current;
      if (!held || !el || !held.moved) return;
      const box = el.getBoundingClientRect();
      const reach = (side: "left" | "right") => {
        const slack = side === "left" ? held.last - box.left : box.right - held.last;
        return slack < EDGE ? Math.min(1, (EDGE - slack) / EDGE) : 0;
      };
      const push = reach("right") - reach("left");
      if (push !== 0) {
        const before = el.scrollLeft;
        el.scrollLeft = before + Math.sign(push) * Math.ceil(Math.abs(push) * STEP);
        if (el.scrollLeft !== before) {
          const gap = gapAt(held.last);
          if (gap) {
            held.gap = gap.gap;
            setDrop(gap);
          }
        }
      }
      frame = requestAnimationFrame(tick);
    };

    const onMove = (event: PointerEvent) => {
      const held = drag.current;
      if (!held) return;
      held.last = event.clientX;
      // A press is not a drag until it has travelled. A tab that took the
      // dragged look for every click would flicker on the way to somewhere.
      if (!held.moved) {
        if (Math.abs(event.clientX - held.x) < DRAG_SLOP) return;
        held.moved = true;
        setDragged(held.name);
        if (!frame) frame = requestAnimationFrame(tick);
      }
      const gap = gapAt(event.clientX);
      if (!gap) return;
      held.gap = gap.gap;
      setDrop(gap);
    };
    const onUp = () => {
      const held = drag.current;
      drag.current = null;
      setDragged(null);
      setDrop(null);
      if (frame) cancelAnimationFrame(frame);
      frame = 0;
      if (!held || !held.moved || held.gap === null) return;
      // A gap counts the tabs as they stand, the dragged one included, so a
      // drop to its own right lands one place short of it.
      const to = held.gap > held.from ? held.gap - 1 : held.gap;
      if (to !== held.from) onReorder(held.from, to);
    };
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onUp);
    return () => {
      if (frame) cancelAnimationFrame(frame);
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onUp);
    };
  }, [onReorder, gapAt]);

  /** The tabs' left edges in scroll coordinates, which the arrows step between. */
  const edges = useCallback(() => {
    const el = strip.current;
    if (!el) return [];
    const origin = el.getBoundingClientRect().left - el.scrollLeft;
    return [...el.querySelectorAll<HTMLElement>("[data-sheet]")].map((tab) =>
      Math.round(tab.getBoundingClientRect().left - origin),
    );
  }, []);

  // Measured against the strip *plus* the room the dots are taking, so that
  // what this answers is "do the tabs fit without them".
  const overflowing = bar.total > bar.view + bar.more + 1;
  const atStart = bar.left <= 0;
  const atEnd = bar.left + bar.view >= bar.total - 1;

  /**
   * How far into the row the tabs begin. It follows the arrows, which change
   * with the overflow, rather than the tabs themselves — so it is read again
   * when a split needs the strip's own limit, not on every scroll.
   */
  useLayoutEffect(() => {
    const left = strip.current?.offsetLeft ?? 0;
    setStripLeft((prev) => (prev === left ? prev : left));
  }, [splitX, overflowing]);

  const step = useCallback(
    (direction: 1 | -1) => {
      const node = strip.current;
      if (!node) return;
      const stops = edges();
      // The nearest tab edge strictly off to that side, so a press always
      // moves the strip by at least one tab rather than a nudge.
      const target =
        direction > 0
          ? (stops.find((edge) => edge > node.scrollLeft + 1) ?? node.scrollWidth)
          : ([...stops].reverse().find((edge) => edge < node.scrollLeft - 1) ?? 0);
      node.scrollTo({ left: target, behavior: "smooth" });
    },
    [edges],
  );

  /** Ctrl+click on an arrow: the whole way to that end of the tabs, which is
   *  what Excel's own help gives as the way to reach the first or last sheet. */
  const jump = useCallback((direction: 1 | -1) => {
    const node = strip.current;
    if (!node) return;
    node.scrollTo({
      left: direction < 0 ? 0 : node.scrollWidth,
      behavior: "smooth",
    });
  }, []);

  /**
   * The sheet the "…" at that end belongs to: the one just past the tabs that
   * are wholly on screen, which is what the dots there are the clue about.
   *
   * Pressing it makes that sheet current and brings it into view — it does not
   * merely scroll — so pressing it again walks the selection one sheet further
   * in the same direction, and the dots on that side go out once the first (or
   * last) sheet is wholly visible.
   */
  const reveal = useCallback(
    (direction: 1 | -1) => {
      const node = strip.current;
      if (!node) return;
      const box = node.getBoundingClientRect();
      const tabs = [...node.querySelectorAll<HTMLElement>("[data-sheet]")];
      const whole = tabs.filter((tab) => {
        const rect = tab.getBoundingClientRect();
        return rect.left >= box.left - 1 && rect.right <= box.right + 1;
      });
      const edge = direction < 0 ? whole[0] : whole[whole.length - 1];
      if (!edge) return;
      const name = tabs[tabs.indexOf(edge) + direction]?.dataset.sheet;
      if (name) onSelect(name);
    },
    [onSelect],
  );

  const arrowClass = (enabled: boolean) =>
    cn(
      // A disabled arrow still belongs to the right-click list, so it must not
      // hold the pointer: the press has to reach the box around it.
      "flex items-center border-border px-1.5 disabled:pointer-events-none",
      enabled
        ? "text-muted-foreground hover:bg-accent/40 hover:text-foreground"
        : "text-muted-foreground/30",
    );

  /**
   * The list menu's rows, narrowed by its filter. Matched on the name alone and
   * case-insensitively, the same rule the sidebar's own list uses.
   */
  const needle = listFilter.trim().toLowerCase();
  const listed = needle
    ? sheets.filter((sheet) => sheet.name.toLowerCase().includes(needle))
    : sheets;

  return (
    <div
      data-sheet-strip
      className="relative flex shrink-0 items-stretch border-t border-border bg-muted/40"
    >
      {/*
        Excel's sheet list hangs off a right-click on the tab arrows: with more
        sheets than fit, it is how you reach one without walking the arrows. The
        press opens it, and the menu is drawn further down with the tab's colour
        menu — both hang off the pointer, which a context menu cannot do.
      */}
      <div
        className="flex shrink-0 items-stretch"
        onContextMenu={(event) => {
          event.preventDefault();
          setListMenu({ x: event.clientX, y: event.clientY });
        }}
      >
        <Hint label={t("sheets.scrollLeft")}>
          <button
            type="button"
            aria-label={t("sheets.scrollLeft")}
            disabled={!overflowing || atStart}
            onClick={(event) => (event.ctrlKey || event.metaKey ? jump(-1) : step(-1))}
            className={cn(arrowClass(overflowing && !atStart), "border-r")}
          >
            <ChevronLeft className="size-3.5" />
          </button>
        </Hint>
        <Hint label={t("sheets.scrollRight")}>
          <button
            type="button"
            aria-label={t("sheets.scrollRight")}
            disabled={!overflowing || atEnd}
            onClick={(event) => (event.ctrlKey || event.metaKey ? jump(1) : step(1))}
            className={cn(arrowClass(overflowing && !atEnd), "border-r")}
          >
            <ChevronRight className="size-3.5" />
          </button>
        </Hint>
      </div>

      {/*
        Excel's "…": with tabs hidden past the end of the strip, it puts three
        dots at that end as the clue that there are more, and pressing them
        makes the sheet just beyond what is on screen current and scrolls it
        into view — see `reveal`. Both ends do that, so pressing one again walks
        the selection one sheet further that way.

        Each end keeps its slot even when nothing is hidden that way, and then
        draws *nothing*: the gap stays but the dots go. Excel's own screenshots
        of a tab bar at its first sheet show exactly that, and it is the right
        shape for the row besides — a slot that came and went would shift every
        tab along by its width the moment the strip reached that end.

        It stands beside the strip rather than over it, so the dots take the
        room the tabs then cannot: that is how Excel lays it out too, and it
        keeps the tabs scrolling under nothing.
      */}
      {overflowing && (
        <Hint label={t("sheets.moreLeft")}>
          <button
            ref={moreLeft}
            type="button"
            aria-label={t("sheets.moreLeft")}
            disabled={atStart}
            onClick={() => reveal(-1)}
            className={cn(arrowClass(!atStart), "border-r px-1")}
          >
            <Ellipsis className={cn("size-3.5", atStart && "invisible")} />
          </button>
        </Hint>
      )}

      <div
        ref={strip}
        onScroll={sync}
        // A split drawing its bars in this row leaves them the ground up to the
        // line: the tabs take what they need and stop there, scrolling inside
        // it once they no longer fit.
        className={cn(
          "relative flex items-stretch overflow-x-auto [scrollbar-width:none] [&::-webkit-scrollbar]:hidden",
          splitX == null ? "min-w-24 flex-1" : "flex-none",
        )}
        style={splitX == null ? undefined : { maxWidth: Math.max(0, splitX - stripLeft) }}
      >
        {/*
          Where the tab being carried would land. The strip itself does not
          move — Excel keeps the tabs where they are and draws a line at the gap
          the sheet would drop into, which is what makes letting go somewhere
          else the way to call the drag off.
        */}
        {drop && (
          <span
            aria-hidden
            className="pointer-events-none absolute inset-y-0 z-10 w-0.5 bg-[#107C41]"
            style={{ left: drop.x - 1 }}
          />
        )}
        {sheets.map((sheet, index) => (
          <SheetTab
            key={sheet.name}
            t={t}
            sheet={sheet}
            index={index}
            active={active}
            selected={selected}
            colors={colors}
            editing={editing}
            editorRef={editorRef}
            dragged={dragged}
            dragRef={drag}
            onTabClick={onTabClick}
            onEditing={setEditing}
            onMenu={setMenu}
          />
        ))}
      </div>

      {overflowing && (
        <Hint label={t("sheets.moreRight")}>
          <button
            ref={moreRight}
            type="button"
            aria-label={t("sheets.moreRight")}
            disabled={atEnd}
            onClick={() => reveal(1)}
            className={cn(arrowClass(!atEnd), "border-l px-1")}
          >
            <Ellipsis className={cn("size-3.5", atEnd && "invisible")} />
          </button>
        </Hint>
      )}

      <SheetListMenu
        t={t}
        open={listMenu !== null}
        onOpenChange={(open) => {
          if (!open) {
            setListMenu(null);
            // Every opening starts from the whole list: a filter that outlived
            // its menu would hide sheets without saying so.
            setListFilter("");
          }
        }}
        anchor={listMenu}
        filter={listFilter}
        onFilter={setListFilter}
        inputRef={listInput}
        listed={listed}
        active={active}
        onSelect={onSelect}
      />

      <TabColorMenu
        t={t}
        open={menu !== null}
        onOpenChange={(open) => {
          if (!open) setMenu(null);
        }}
        anchor={menu}
        menuRef={tabMenu}
        sheets={sheets}
        hiddenCount={hiddenCount}
        selected={selected}
        colors={colors}
        onUnhide={onUnhide}
        onHide={onHide}
        onColor={onColor}
      />

      {trailing}
    </div>
  );
}
