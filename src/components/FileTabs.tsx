import {
  AppWindow,
  Check,
  ChevronDown,
  Copy,
  FolderOpen,
  PanelLeftClose,
  PanelRightClose,
  Plus,
  RotateCw,
  SquareArrowOutUpRight,
  X,
  XCircle,
  XSquare,
} from "lucide-react";
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type MouseEvent as ReactMouseEvent,
} from "react";
import { useTranslation } from "react-i18next";

import {
  ContextMenu,
  ContextMenuContent,
  ContextMenuItem,
  ContextMenuSeparator,
  ContextMenuSub,
  ContextMenuSubContent,
  ContextMenuSubTrigger,
  ContextMenuTrigger,
} from "@/components/ui/context-menu";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Hint } from "@/components/Hint";
import { Accelerated, acceleratorOf, pickByAccelerator } from "@/components/Accelerated";
import { copyText } from "@/lib/clipboard";
import { readTreeRoots, relativeUnderRoots } from "@/lib/fileTree";
import { toast } from "sonner";
import { invoke } from "@tauri-apps/api/core";
import { getCurrentWindow } from "@tauri-apps/api/window";
import { openPath, revealItemInDir } from "@tauri-apps/plugin-opener";
import { cn } from "@/lib/utils";

/** How far a press has to travel before it is a drag rather than a click. */
const DRAG_SLOP = 4;

/**
 * How far past the strip a drag has to be let go before it is a tab torn out
 * of the window rather than a place in the strip. Enough that a reorder can
 * wander off the row a little without opening a window.
 */
const TEAR_OFF_GAP = 12;

/**
 * Middle-click closes a tab, the gesture every browser puts on one. It listens
 * for `auxclick` rather than `mousedown` so that a left press still selects the
 * tab on release, and it takes the whole tab rather than just its × — the name
 * is the part being aimed at.
 */
function middleClose(close: () => void) {
  return (event: ReactMouseEvent) => {
    if (event.button !== 1) return;
    close();
  };
}

export interface FileTab {
  path: string;
  fileName: string;
}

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
  /** Whether the start page has a tab of its own at the moment. */
  homeOpen: boolean;
  /** Whether that tab is the one showing. */
  atHome: boolean;
  /** Show the start page. */
  onHome: () => void;
  /** Close its tab, which goes back to the workbook that was showing. */
  onCloseHome: () => void;
  /**
   * The "+" at the end of the strip. It opens the picker when the start page is
   * already showing, and opens the start page otherwise.
   */
  onNew: () => void;
}

export function FileTabs({
  tabs,
  active,
  onSelect,
  onClose,
  onCloseMany,
  onReload,
  onReorder,
  homeOpen,
  atHome,
  onHome,
  onCloseHome,
  onNew,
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
  useEffect(sync, [tabs, homeOpen, sync]);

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
   * A tab that has just been handed to another window: the tab goes, and a
   * window left with nothing at all follows it — a browser closes the window
   * it emptied. A start page of its own is something to stay for.
   */
  const finishMove = useCallback(
    (path: string) => {
      onClose(path);
      if (tabs.length === 1 && !homeOpen) {
        void getCurrentWindow()
          .close()
          .catch(() => {});
      }
    },
    [onClose, tabs.length, homeOpen],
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
  const had = useRef({ files: 0, home: false });
  useLayoutEffect(() => {
    const grew = tabs.length > had.current.files || (homeOpen && !had.current.home);
    had.current = { files: tabs.length, home: homeOpen };
    if (!grew) return;
    // Whichever kind of tab it is, the new one is the last in the strip.
    strip.current?.lastElementChild?.scrollIntoView({ block: "nearest", inline: "end" });
  }, [tabs.length, homeOpen]);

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

  if (tabs.length === 0 && !homeOpen) return null;

  // A relative path is measured from a folder the tree starts at, so only a
  // workbook below one of those roots has a shorter name to offer.
  const roots = readTreeRoots();

  return (
    <div className="flex shrink-0 items-stretch border-b border-border bg-muted/40">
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
        className="flex min-w-0 flex-1 items-stretch overflow-x-auto"
      >
        {tabs.map((tab, index) => {
          const isActive = tab.path === active;
          const others = tabs.filter((one) => one.path !== tab.path);
          const left = tabs.slice(0, index);
          const right = tabs.slice(index + 1);
          const relative = relativeUnderRoots(roots, tab.path);
          return (
            <ContextMenu key={tab.path}>
              <ContextMenuTrigger asChild>
                <div
                  data-file-tab={tab.path}
                  onPointerDown={(event) => holdTab(event, tab.path, index)}
                  // The whole tab is the target, not just the name inside it:
                  // the padding, the room the × leaves, and the rule under the
                  // tab are all part of the tab as it reads on screen, and a
                  // press on any of them means this tab.
                  onClick={() => onSelect(tab.path)}
                  className={cn(
                    "group flex max-w-64 shrink-0 cursor-grab items-center gap-1 border-r border-b-2 border-border px-2 py-1 text-xs select-none",
                    isActive
                      ? "border-b-[#107C41] bg-background font-medium text-foreground"
                      : "border-b-transparent text-muted-foreground hover:bg-accent/40 hover:text-foreground",
                    dragged === tab.path && "cursor-grabbing opacity-70",
                  )}
                  onAuxClick={middleClose(() => onClose(tab.path))}
                >
                  <Hint label={tab.path}>
                    <button type="button" className="cursor-grab truncate">
                      {tab.fileName}
                    </button>
                  </Hint>
                  <button
                    type="button"
                    data-tab-close
                    aria-label={t("tabs.close", { name: tab.fileName })}
                    className={cn(
                      "rounded-sm p-0.5 transition-opacity hover:bg-accent",
                      isActive ? "opacity-60" : "opacity-0 group-hover:opacity-60",
                    )}
                    onClick={(event) => {
                      // The tab under it would otherwise take the press as a
                      // click of its own and switch to the tab being closed.
                      event.stopPropagation();
                      onClose(tab.path);
                    }}
                  >
                    <X className="size-3" />
                  </button>
                </div>
              </ContextMenuTrigger>
              {/* The menu follows the one order every context menu in the app
                  keeps: what the entry itself does, then what the system opens
                  it with, then its name and paths — what is worth having
                  somewhere else, a bug report or a chat message — then where it
                  sits on disk. Reading a tab again is for the workbook that
                  changed underneath us, which Excel being open on it is the
                  usual cause of; a window of its own is the other thing a tab
                  can do, and the tab goes with it. */}
              <ContextMenuContent className="min-w-44" onKeyDown={pickByAccelerator}>
                <ContextMenuItem
                  className="text-xs"
                  data-accelerator={acceleratorOf(t("tabs.reload"))}
                  icon={<RotateCw />}
                  onSelect={() => onReload(tab.path)}
                >
                  <Accelerated label={t("tabs.reload")} />
                </ContextMenuItem>
                <ContextMenuItem
                  className="text-xs"
                  icon={<SquareArrowOutUpRight />}
                  onSelect={() => moveToNewWindow(tab.path)}
                >
                  {t("tabs.openInNewWindow")}
                </ContextMenuItem>
                <ContextMenuSeparator />
                <ContextMenuSub>
                  <ContextMenuSubTrigger className="text-xs" icon={<AppWindow />}>
                    {t("tabs.openWith")}
                  </ContextMenuSubTrigger>
                  <ContextMenuSubContent>
                    <ContextMenuItem
                      className="text-xs"
                      onSelect={() => {
                        // The harness has no desktop behind it; a view must not
                        // fail because of where it was opened.
                        void openPath(tab.path).catch(() => toast.error(t("toast.openFailed")));
                      }}
                    >
                      {t("tabs.openDefault")}
                    </ContextMenuItem>
                  </ContextMenuSubContent>
                </ContextMenuSub>
                <ContextMenuSub>
                  <ContextMenuSubTrigger className="text-xs" icon={<Copy />}>
                    {t("tabs.copy")}
                  </ContextMenuSubTrigger>
                  <ContextMenuSubContent>
                    <ContextMenuItem
                      className="text-xs"
                      onSelect={() => {
                        void copyText(tab.fileName).then((ok) =>
                          ok
                            ? toast.success(t("toast.copied"))
                            : toast.error(t("toast.copyFailed")),
                        );
                      }}
                    >
                      {t("tabs.copyName")}
                    </ContextMenuItem>
                    <ContextMenuItem
                      className="text-xs"
                      onSelect={() => {
                        void copyText(tab.path).then((ok) =>
                          ok
                            ? toast.success(t("toast.copied"))
                            : toast.error(t("toast.copyFailed")),
                        );
                      }}
                    >
                      {t("tabs.copyPath")}
                    </ContextMenuItem>
                    {/* Only below one of the tree's roots: nowhere else is
                        there a shorter name than the absolute one above. */}
                    {relative !== null && (
                      <ContextMenuItem
                        className="text-xs"
                        onSelect={() => {
                          void copyText(relative).then((ok) =>
                            ok
                              ? toast.success(t("toast.copied"))
                              : toast.error(t("toast.copyFailed")),
                          );
                        }}
                      >
                        {t("tabs.copyRelativePath")}
                      </ContextMenuItem>
                    )}
                  </ContextMenuSubContent>
                </ContextMenuSub>
                <ContextMenuItem
                  className="text-xs"
                  icon={<FolderOpen />}
                  onSelect={() => {
                    // The harness has no file manager behind it; a view must not
                    // fail because of where it was opened.
                    void revealItemInDir(tab.path).catch(() => toast.error(t("toast.openFailed")));
                  }}
                >
                  {t("tabs.reveal")}
                </ContextMenuItem>
                <ContextMenuSeparator />
                {/* Closing, last and together: the one under the pointer, then
                    the sweep options — greyed out when there is nothing for them
                    to take away — and "close all" behind its own rule, since it
                    is the one command here with no undo behind it. A viewer's
                    menu is opened to get at the path or to read the file again
                    far more often than to shut it. */}
                <ContextMenuItem
                  className="text-xs"
                  data-accelerator={acceleratorOf(t("tabs.closeThis"))}
                  icon={<X />}
                  onSelect={() => onClose(tab.path)}
                >
                  <Accelerated label={t("tabs.closeThis")} />
                </ContextMenuItem>
                <ContextMenuItem
                  className="text-xs"
                  icon={<XSquare />}
                  disabled={others.length === 0}
                  onSelect={() =>
                    onCloseMany(
                      others.map((one) => one.path),
                      tab.path,
                    )
                  }
                >
                  {t("tabs.closeOthers")}
                </ContextMenuItem>
                <ContextMenuItem
                  className="text-xs"
                  icon={<PanelLeftClose />}
                  disabled={left.length === 0}
                  onSelect={() =>
                    onCloseMany(
                      left.map((one) => one.path),
                      tab.path,
                    )
                  }
                >
                  {t("tabs.closeLeft")}
                </ContextMenuItem>
                <ContextMenuItem
                  className="text-xs"
                  icon={<PanelRightClose />}
                  disabled={right.length === 0}
                  onSelect={() =>
                    onCloseMany(
                      right.map((one) => one.path),
                      tab.path,
                    )
                  }
                >
                  {t("tabs.closeRight")}
                </ContextMenuItem>
                <ContextMenuSeparator />
                <ContextMenuItem
                  className="text-xs"
                  icon={<XCircle />}
                  onSelect={() => onCloseMany(tabs.map((one) => one.path))}
                >
                  {t("tabs.closeAll")}
                </ContextMenuItem>
              </ContextMenuContent>
            </ContextMenu>
          );
        })}

        {/*
          The start page, as a tab of its own. It exists only once the "+" has
          been pressed, and its own × puts the workbook that was showing back.
        */}
        {homeOpen && (
          <div
            className={cn(
              "group flex shrink-0 items-center gap-1 border-r border-border px-2 py-1 text-xs",
              atHome ? "bg-background text-foreground" : "text-muted-foreground hover:bg-accent/40",
            )}
            onClick={onHome}
            onAuxClick={middleClose(onCloseHome)}
          >
            <button type="button" className="truncate">
              {t("tabs.new")}
            </button>
            <button
              type="button"
              aria-label={t("tabs.close", { name: t("tabs.new") })}
              className={cn(
                "rounded-sm p-0.5 transition-opacity hover:bg-accent",
                atHome ? "opacity-60" : "opacity-0 group-hover:opacity-60",
              )}
              onClick={(event) => {
                event.stopPropagation();
                onCloseHome();
              }}
            >
              <X className="size-3" />
            </button>
          </div>
        )}
      </div>

      {/*
        What is open, listed. The tabs that no longer fit are still open files,
        and this is how one is reached without walking the strip to the end —
        Chrome and Firefox keep the same chevron at the end of their tab strips,
        and it appears on the same condition: the moment the tabs stop fitting.
        It stands beside the strip rather than over it, so nothing scrolls under
        it and no tab is ever half behind it.
      */}
      {overflowing && (
        <DropdownMenu>
          <Hint label={t("tabs.list")}>
            <DropdownMenuTrigger asChild>
              <button
                ref={more}
                type="button"
                aria-label={t("tabs.list")}
                className="flex shrink-0 items-center border-l border-border px-2 text-muted-foreground hover:bg-accent/40 hover:text-foreground"
              >
                <ChevronDown className="size-3.5" />
              </button>
            </DropdownMenuTrigger>
          </Hint>
          <DropdownMenuContent align="end" className="min-w-56">
            <DropdownMenuLabel className="text-[10px]">{t("tabs.list")}</DropdownMenuLabel>
            {tabs.map((tab) => (
              <Row
                key={tab.path}
                label={tab.fileName}
                title={tab.path}
                current={tab.path === active}
                onSelect={() => onSelect(tab.path)}
                onClose={() => onClose(tab.path)}
                closeLabel={t("tabs.close", { name: tab.fileName })}
              />
            ))}
            {homeOpen && (
              <Row
                label={t("tabs.new")}
                current={atHome}
                onSelect={onHome}
                onClose={onCloseHome}
                closeLabel={t("tabs.close", { name: t("tabs.new") })}
              />
            )}
          </DropdownMenuContent>
        </DropdownMenu>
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

/**
 * One line of the open-files list: what it is, whether it is the one showing,
 * and a way to close it.
 *
 * The × is a button inside the item, so its press has to be kept from reaching
 * the item — otherwise closing a file would also switch to it and shut the list,
 * which is the opposite of what a list you are tidying up should do.
 */
function Row({
  label,
  title,
  current,
  onSelect,
  onClose,
  closeLabel,
}: {
  label: string;
  title?: string;
  current: boolean;
  onSelect: () => void;
  onClose: () => void;
  closeLabel: string;
}) {
  const keep = (event: ReactMouseEvent) => event.stopPropagation();
  return (
    <DropdownMenuItem
      className="text-xs"
      // The tick sits in the icon column, which is held open for every line
      // whether or not it is the one showing.
      icon={current ? <Check /> : null}
      onSelect={onSelect}
    >
      <span className="min-w-0 flex-1 truncate" title={title ?? label}>
        {label}
      </span>
      <Hint label={closeLabel}>
        <button
          type="button"
          aria-label={closeLabel}
          onPointerDown={keep}
          onPointerUp={keep}
          onClick={(event) => {
            keep(event);
            onClose();
          }}
          className="shrink-0 rounded-sm p-0.5 text-muted-foreground hover:bg-accent hover:text-foreground"
        >
          <X className="size-3" />
        </button>
      </Hint>
    </DropdownMenuItem>
  );
}
