import { Home, Plus } from "lucide-react";
import { useCallback, useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import { useTranslation } from "react-i18next";
import { toast } from "sonner";
import { invoke } from "@tauri-apps/api/core";

import { Hint } from "@/components/shared/Hint";
import { readTreeRoots } from "@/lib/data/fileTree";
import { cn } from "@/lib/ui/utils";
import { DRAG_SLOP, TEAR_OFF_GAP, type FileTab } from "@/components/app/FileTabsShared";
import { FileTabItem } from "@/components/app/FileTabItem";
import { OpenFilesList } from "@/components/app/OpenFilesList";

interface FileTabsProps {
  tabs: FileTab[];
  active: string | null;
  onSelect: (path: string) => void;
  onClose: (path: string) => void;
  /**
   * Closes several tabs in one go — the ones the strip's menu takes away at
   * once. `activate` is the tab the reader aimed at: it is the one left
   * showing when it survives, the way a browser leaves the tab you closed the
   * others from.
   */
  onCloseMany: (paths: string[], activate?: string) => void;
  /** Reads a workbook again from disk, for a file that has changed under us. */
  onReload: (path: string) => void;
  /** A tab dragged to another place in the strip: both are indices into `tabs`. */
  onReorder: (from: number, to: number) => void;
  /** Whether the start page is the one showing. */
  atHome: boolean;
  /** Show the start page. */
  onHome: () => void;
  /** The "+" at the end of the strip: a new tab, or the picker once the start page is showing. */
  onNew: () => void;
  /** What stands at the head of the strip: the app menu. */
  leading?: ReactNode;
}

/**
 * The strip of open workbooks above the ribbon, led by the app menu. The start
 * page is a tab of its own at the end, always there and never closed.
 *
 * The tabs scroll and can be dragged into another order — or out of the window,
 * where the backend gives the dragged tab a window of its own. The tabs and
 * their menus live in `FileTabItem`, the list behind the chevron in
 * `OpenFilesList`; this file owns the strip's scroll, its drag and the ghost
 * window that follows the pointer.
 */
export function FileTabs({
  tabs,
  active,
  onSelect,
  onClose,
  onCloseMany,
  onReload,
  onReorder,
  atHome,
  onHome,
  onNew,
  leading,
}: FileTabsProps) {
  const { t } = useTranslation();
  const strip = useRef<HTMLDivElement>(null);
  /** The ▼ itself, measured so it is not counted as room the tabs have. */
  const more = useRef<HTMLButtonElement>(null);
  /**
   * What the strip is holding against what it can show, which is what decides
   * whether the ▼ is needed. The ▼'s own width is added back on the right —
   * counting it would keep the button up for good once a file was closed, since
   * the room it takes can be the room that would have made the tabs fit.
   */
  const [bar, setBar] = useState({ view: 0, total: 0, more: 0 });
  /** The press that may yet become a drag, and which tab it is holding. */
  const drag = useRef<{
    path: string;
    name: string;
    active: boolean;
    index: number;
    x: number;
    y: number;
    moved: boolean;
  } | null>(null);
  const [dragged, setDragged] = useState<string | null>(null);
  /** One ghost move in flight at a time: the pointer speaks faster than the IPC. */
  const following = useRef(false);

  const sync = useCallback(() => {
    const node = strip.current;
    if (!node) return;
    setBar({
      view: node.clientWidth,
      total: node.scrollWidth,
      more: more.current?.offsetWidth ?? 0,
    });
  }, []);

  useEffect(() => {
    const node = strip.current;
    if (!node) return;
    const observer = new ResizeObserver(sync);
    observer.observe(node);
    sync();
    return () => observer.disconnect();
  }, [sync]);

  // Another workbook brings a tab of another width, and the strip's own box does
  // not change when it does — so the observer above never hears about it.
  useEffect(sync, [tabs, sync]);

  // The strip's native scrollbar stays hidden so it never takes height from
  // the tabs; a wheel over them scrolls them sideways instead.
  useEffect(() => {
    const node = strip.current;
    if (!node) return;
    const onWheel = (event: WheelEvent) => {
      if (node.scrollWidth <= node.clientWidth) return;
      const delta = Math.abs(event.deltaX) > Math.abs(event.deltaY) ? event.deltaX : event.deltaY;
      if (delta === 0) return;
      const unit = event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? node.clientWidth : 1;
      event.preventDefault();
      node.scrollLeft += delta * unit;
    };
    node.addEventListener("wheel", onWheel, { passive: false });
    return () => node.removeEventListener("wheel", onWheel);
  }, []);

  // While a tab is being dragged, the whole document takes the closed hand:
  // the pointer crosses the grid and the ribbon, which set cursors of their
  // own, and only a rule over everything keeps it.
  useEffect(() => {
    if (dragged === null) return;
    const root = document.documentElement;
    root.classList.add("tab-dragging");
    return () => root.classList.remove("tab-dragging");
  }, [dragged]);

  /**
   * The ghost is its own always-on-top window, so it is the backend that draws
   * and moves it — the pointer can leave this window, and a page-bound element
   * would be cut off at its edge. Only its position is sent, and only one at a
   * time: moves keep arriving faster than an IPC round trip.
   */
  const followGhost = useCallback(() => {
    if (following.current) return;
    following.current = true;
    void invoke("move_drag_ghost")
      .catch(() => {})
      .finally(() => {
        following.current = false;
      });
  }, []);

  const showGhost = useCallback((name: string, active: boolean) => {
    void invoke("show_drag_ghost", { name, active }).catch(() => {});
  }, []);

  const hideGhost = useCallback(() => {
    void invoke("hide_drag_ghost").catch(() => {});
  }, []);

  const overflowing = bar.total > bar.view + bar.more + 1;

  /**
   * A tab that has just been handed to another window: the tab goes. The window
   * stays, the start page being something to stay for.
   */
  const finishMove = useCallback(
    (path: string) => {
      onClose(path);
    },
    [onClose],
  );

  /**
   * The menu's "new window": the tab is moved into a window of its own, the
   * way a browser moves one rather than opening the file twice. The tab stays
   * here until that window is really up.
   */
  const moveToNewWindow = useCallback(
    (path: string) => {
      void invoke("open_in_new_window", { path })
        .then(() => finishMove(path))
        .catch(() => toast.error(t("toast.openFailed")));
    },
    [finishMove, t],
  );

  /**
   * A tab let go outside the strip: the window under the pointer takes the
   * file if there is one — the browser's drag back in, and the way home from a
   * torn-off window — and a window of its own receives it otherwise. The tab
   * goes once the other side is really up.
   */
  const dropTab = useCallback(
    (path: string) => {
      void invoke<boolean>("move_tab_to_window", { path })
        .then(async (taken) => {
          if (!taken) await invoke("open_in_new_window", { path });
          finishMove(path);
        })
        .catch(() => toast.error(t("toast.openFailed")));
    },
    [finishMove, t],
  );

  /**
   * A tab that has just been added is the one being looked for, and it arrives
   * at the end of the strip — past the edge whenever the strip is full. So the
   * strip scrolls it in: pressing "+", or opening a workbook any other way,
   * shows the new tab rather than leaving it beyond the last one on screen.
   *
   * Laid out rather than painted, because scrolling after the frame is drawn is
   * a frame with the tab still hidden — which is the whole thing being fixed.
   */
  const had = useRef({ files: 0 });
  useLayoutEffect(() => {
    const grew = tabs.length > had.current.files;
    had.current = { files: tabs.length };
    if (!grew) return;
    // The new tab is the last in the strip.
    strip.current?.lastElementChild?.scrollIntoView({ block: "nearest", inline: "end" });
  }, [tabs.length]);

  /**
   * The tab a click picked is the one being looked for, and the tree often
   * points at a workbook whose tab sits past the strip's edge. That is not a
   * growth, so the effect above never hears about it: selecting a workbook
   * that was already open has to bring its tab in here.
   *
   * The strip moves only when the tab is really out of sight, and only as far
   * as it takes — a tab already showing must not shift the row under the
   * pointer that picked it.
   */
  useLayoutEffect(() => {
    const node = strip.current;
    if (!node || active === null) return;
    const tab = [...node.querySelectorAll<HTMLElement>("[data-file-tab]")].find(
      (one) => one.dataset.fileTab === active,
    );
    if (!tab) return;
    const box = node.getBoundingClientRect();
    const rect = tab.getBoundingClientRect();
    if (rect.left < box.left) node.scrollLeft += rect.left - box.left;
    else if (rect.right > box.right) node.scrollLeft += rect.right - box.right;
  }, [active, tabs]);

  /**
   * The tab the pointer is over, as a place in the strip. Each tab is passed
   * once the pointer is past its middle, which is what makes the one being
   * dragged change places with the one under it rather than only at its edge.
   */
  const placeAt = (clientX: number) => {
    const nodes = [...(strip.current?.querySelectorAll<HTMLElement>("[data-file-tab]") ?? [])];
    let place = 0;
    nodes.forEach((node, index) => {
      const rect = node.getBoundingClientRect();
      if (clientX >= rect.left + rect.width / 2) place = index;
    });
    return place;
  };

  /**
   * The listeners live on the window, not on the tab: a drag leaves the tab
   * immediately, and the pointer has to keep being read over its neighbours —
   * which are the tabs it is changing places with.
   */
  useEffect(() => {
    const onMove = (event: PointerEvent) => {
      const held = drag.current;
      if (!held) return;
      // A press is not a drag until it has travelled. A tab that took the
      // dragged look for every click would flicker on the way to somewhere.
      if (!held.moved) {
        if (
          Math.abs(event.clientX - held.x) < DRAG_SLOP &&
          Math.abs(event.clientY - held.y) < DRAG_SLOP
        ) {
          return;
        }
        held.moved = true;
        setDragged(held.path);
        showGhost(held.name, held.active);
        // The listeners are on the window, but a pointer that leaves the
        // webview is no longer reported to it. Capturing keeps the drag alive
        // past the window's edge, which is where a tab is torn off.
        try {
          strip.current?.setPointerCapture(event.pointerId);
        } catch {
          // A pointer that has already gone cannot be captured; the drag then
          // ends at the window's edge like any other.
        }
      }
      followGhost();
      // Out of the strip, up or down, there is no place in it to land in —
      // and letting go there is what tears the tab off.
      const box = strip.current?.getBoundingClientRect();
      if (
        box &&
        (event.clientY < box.top - TEAR_OFF_GAP || event.clientY > box.bottom + TEAR_OFF_GAP)
      )
        return;
      const place = placeAt(event.clientX);
      if (place === held.index) return;
      onReorder(held.index, place);
      // The strip has been reordered under the pointer, so the tab being
      // dragged is at `place` now and the next move is measured from there.
      held.index = place;
    };
    const onUp = (event: PointerEvent) => {
      const held = drag.current;
      if (!held) return;
      drag.current = null;
      setDragged(null);
      if (!held.moved) {
        hideGhost();
        return;
      }
      const box = strip.current?.getBoundingClientRect();
      if (!box) {
        hideGhost();
        return;
      }
      // Let go past the strip's row, or off the window altogether: a window of
      // the tab's own. A drop back on the row is a place in the strip.
      const away =
        event.clientX < 0 ||
        event.clientY < 0 ||
        event.clientX >= window.innerWidth ||
        event.clientY >= window.innerHeight ||
        event.clientY < box.top - TEAR_OFF_GAP ||
        event.clientY > box.bottom + TEAR_OFF_GAP;
      if (!away) {
        hideGhost();
        return;
      }
      // The ghost sits under the pointer; it goes before the drop asks what
      // window that pointer is over, or the ghost would answer for itself.
      void invoke("hide_drag_ghost")
        .catch(() => {})
        .then(() => dropTab(held.path));
    };
    const onCancel = () => {
      hideGhost();
      drag.current = null;
      setDragged(null);
    };
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp);
    window.addEventListener("pointercancel", onCancel);
    return () => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
      window.removeEventListener("pointercancel", onCancel);
    };
  }, [onReorder, dropTab, followGhost, showGhost, hideGhost]);

  /**
   * A press on a tab, held until it moves. The × is the one part of a tab that
   * is not a handle: it closes, so a press on it is left to do that.
   */
  const holdTab = (event: React.PointerEvent, path: string, index: number) => {
    if (event.button !== 0) return;
    if ((event.target as HTMLElement).closest("[data-tab-close]")) return;
    const tab = tabs.find((one) => one.path === path);
    drag.current = {
      path,
      name: tab?.fileName ?? "",
      active: path === active,
      index,
      x: event.clientX,
      y: event.clientY,
      moved: false,
    };
  };

  // A relative path is measured from a folder the tree starts at, so only a
  // workbook below one of those roots has a shorter name to offer.
  const roots = readTreeRoots();

  return (
    <div className="flex h-10 shrink-0 items-stretch border-b border-border bg-[#EBEBEB] dark:bg-muted/40">
      {leading}
      {/* The start page: first in the row, always there, and it cannot be
          closed. It sits outside the scroller so a full strip can never push
          it out of sight. */}
      <div
        className={cn(
          "relative mt-1.5 flex shrink-0 items-center gap-1.5 rounded-t-[10px] border-b-2 px-3 text-xs",
          atHome
            ? "border-b-[#107C41] bg-background text-foreground"
            : "border-b-transparent text-muted-foreground hover:bg-accent/40",
        )}
        onClick={onHome}
      >
        {atHome && (
          <>
            <span
              aria-hidden
              className="pointer-events-none absolute -bottom-0.5 -left-2.5 size-2.5 bg-[radial-gradient(circle_at_0_0,transparent_9.5px,var(--background)_10px)] dark:hidden"
            />
            <span
              aria-hidden
              className="pointer-events-none absolute -right-2.5 -bottom-0.5 size-2.5 bg-[radial-gradient(circle_at_100%_0,transparent_9.5px,var(--background)_10px)] dark:hidden"
            />
          </>
        )}
        <Home className="size-3.5 shrink-0" />
        <button type="button" className="truncate">
          {t("tabs.home")}
        </button>
      </div>
      {/*
        The tabs alone scroll; what stands at either end of them does not.

        A middle press is held back from the browser, which would otherwise read
        it as the start of its own auto-scroll — and that only bites once the
        strip is full, which is exactly when a middle press is worth having: it
        is what closes a tab here. Taking the press leaves the `auxclick` that
        follows to do the closing.
      */}
      <div
        ref={strip}
        onScroll={sync}
        onMouseDown={(event) => {
          if (event.button === 1) event.preventDefault();
        }}
        // A double press on the strip's own empty tail opens another workbook,
        // the same as the "+" beside it. Only the strip itself counts: a tab
        // under the pointer is a tab, and its double press is its own gesture.
        onDoubleClick={(event) => {
          if (event.target === strip.current) onNew();
        }}
        // Padding at either end keeps the edge tabs' feet inside the scroll
        // clip: the first and last tab's quarter-circle feet reach outside the
        // tab itself, and an overflow container would cut them off.
        className="flex min-w-0 flex-1 items-stretch overflow-x-auto px-2.5 [scrollbar-width:none] [&::-webkit-scrollbar]:hidden"
      >
        {tabs.map((tab, index) => (
          <FileTabItem
            key={tab.path}
            t={t}
            tab={tab}
            index={index}
            active={active}
            dragged={dragged}
            tabs={tabs}
            roots={roots}
            holdTab={holdTab}
            onSelect={onSelect}
            onClose={onClose}
            onCloseMany={onCloseMany}
            onReload={onReload}
            moveToNewWindow={moveToNewWindow}
          />
        ))}
      </div>

      {overflowing && (
        <OpenFilesList
          t={t}
          tabs={tabs}
          active={active}
          atHome={atHome}
          onSelect={onSelect}
          onClose={onClose}
          onHome={onHome}
          triggerRef={more}
        />
      )}

      <Hint label={t("tabs.openAnother")}>
        <button
          type="button"
          aria-label={t("tabs.openAnother")}
          onClick={onNew}
          className="flex shrink-0 items-center border-l border-border px-2 text-muted-foreground hover:bg-accent/40 hover:text-foreground"
        >
          <Plus className="size-3.5" />
        </button>
      </Hint>
    </div>
  );
}
