import {
  useEffect,
  useRef,
  useState,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { useTranslation } from "react-i18next";

import { WelcomeCrumbs, type Trail } from "@/components/app/WelcomeCrumbs";
import { WelcomeSidebar } from "@/components/app/WelcomeSidebar";
import { WelcomeToolbar } from "@/components/app/WelcomeToolbar";
import { DetailsView, ListView, TilesView } from "@/components/app/WelcomeViews";
import { Hint } from "@/components/shared/Hint";
import { useHomeColumns } from "@/hooks/app/useHomeColumns";
import { useHomeEntries, type TableRow } from "@/hooks/app/useHomeEntries";
import { folderKey, readPinnedFiles, pinFile, unpinFile } from "@/lib/data/recent";
import { underFolder } from "@/components/sidebar/FileTreeModel";
import { HOME_VIEWS, readHomeView, storeHomeView, type HomeView } from "@/lib/ui/homeView";
import { readHomeSidebarCollapsed, storeHomeSidebarCollapsed } from "@/lib/ui/homeSidebar";
import { nextHomeSort, readHomeSort, storeHomeSort } from "@/lib/ui/homeSort";
import { readWelcomeSpot, storeWelcomeSpot } from "@/lib/ui/welcomeSpot";

interface WelcomeProps {
  onOpen: () => void;
  /** Newest first, the same list the File menu shows. */
  recentFiles: string[];
  /** Drops one workbook from the page, pinned or not. */
  onForgetFile: (path: string) => void;
  /** Those of them the last attempt to open failed on, shown greyed. */
  missingFiles: string[];
  /** Opens one or more workbooks as tabs, in order. */
  onOpenPaths: (paths: string[]) => void;
  /** A folder picked in the page's tree, which the app's open dialogs start in. */
  onFolderPicked: (path: string) => void;
  error: string | null;
  /** The sidebar's width, shared with the workbook's file tree panel. */
  sidebarWidth: number;
  onStartSidebarResize: (event: ReactPointerEvent<HTMLDivElement>) => void;
  /** Opens the settings page from the sidebar's foot, as WPS keeps its own. */
  onOpenSettings: () => void;
  /** Opens the update management section from the sidebar's update mark. */
  onOpenUpdates: () => void;
  /** Whether a workbook is covering the page; it stays mounted behind it. */
  hidden: boolean;
  /** Whether a newer release is waiting; the update mark says so. */
  updateAvailable: boolean;
}

/**
 * The search text survives leaving the start page for a workbook and coming
 * back. The page unmounts while a workbook is open, so its own state would go
 * with it; the rows are derived from the query and the lists again.
 */
let lastQuery = "";

/**
 * The start page: the lists and folder tree on the left, the workbooks on the
 * right as a table that can be searched, filtered by format, and sorted by a
 * column head — the name's from the first frame, as Explorer's own table is.
 */
export function Welcome({
  onOpen,
  recentFiles,
  onForgetFile,
  missingFiles,
  onOpenPaths,
  onFolderPicked,
  error,
  sidebarWidth,
  onStartSidebarResize,
  onOpenSettings,
  onOpenUpdates,
  hidden,
  updateAvailable,
}: WelcomeProps) {
  const { t } = useTranslation();
  const [pinnedFiles, setPinnedFiles] = useState<string[]>(readPinnedFiles);
  const pinned = new Set(pinnedFiles);
  /** Where the page was left last time: the workbook opened from it returns to it. */
  const [spot] = useState(readWelcomeSpot);
  /** Which of the sidebar's two lists the table shows. */
  const [list, setList] = useState<"recent" | "pinned">(spot.list);
  /** The tab above the table: everything, or only the workbooks. */
  const [category, setCategory] = useState<"all" | "sheet">("all");
  const [query, setQueryState] = useState(lastQuery);
  const setQuery = (value: string) => {
    lastQuery = value;
    setQueryState(value);
  };
  /** The folder the table is showing; null for the recent and pinned lists. */
  const [folder, setFolder] = useState<string | null>(spot.folder);
  /**
   * The folders this page has shown and where in that run the table stands.
   * The back and forward buttons walk it the way a file manager's do; going
   * to a new folder drops whatever lay ahead.
   */
  const [trail, setTrail] = useState<Trail>(() =>
    spot.folder ? { paths: [spot.folder], at: 0 } : { paths: [], at: -1 },
  );
  /** The rows a click picked; Ctrl and Shift add to or extend them. */
  const [selected, setSelected] = useState<Set<string>>(() => new Set());
  /** The row a Shift+click measures its range from. */
  const [anchor, setAnchor] = useState<string | null>(null);
  /**
   * The multi-selection the first click of a double click collapsed. A double
   * click on a row that was part of it opens the whole selection, as Explorer's
   * table does.
   */
  const collapsedSelection = useRef<{ path: string; selection: Set<string> } | null>(null);
  useEffect(() => {
    setSelected(new Set());
    setAnchor(null);
    collapsedSelection.current = null;
  }, [folder, list]);
  /** How the list is drawn: the details table, a compact list, or icons. */
  const [view, setView] = useState<HomeView>(readHomeView);
  useEffect(() => storeHomeView(view), [view]);
  /** The column whose head was last clicked, and which way its arrow points. */
  const [sort, setSort] = useState(readHomeSort);
  useEffect(() => storeHomeSort(sort), [sort]);
  /** Whether the sidebar is folded away to its icon rail. */
  const [sidebarCollapsed, setSidebarCollapsed] = useState(readHomeSidebarCollapsed);
  useEffect(() => storeHomeSidebarCollapsed(sidebarCollapsed), [sidebarCollapsed]);

  /** Remembers the page's place, so a workbook opened from it comes back here. */
  useEffect(() => {
    storeWelcomeSpot({ list, folder });
  }, [list, folder]);

  // A folder restored from the last visit is also where the next open dialog
  // should start, without the reader having to pick it again.
  useEffect(() => {
    if (spot.folder) onFolderPicked(spot.folder);
  }, [spot.folder, onFolderPicked]);

  const { gridStyle, startColumnDrag } = useHomeColumns();
  const { base, entries, rows, meta, refresh } = useHomeEntries({
    folder,
    category,
    query,
    list,
    sort,
    recentFiles,
    pinnedFiles,
    missingFiles,
  });
  const rowsRef = useRef(rows);
  rowsRef.current = rows;
  const selectedRef = useRef(selected);
  selectedRef.current = selected;
  const onOpenPathsRef = useRef(onOpenPaths);
  onOpenPathsRef.current = onOpenPaths;

  const togglePinned = (path: string) =>
    setPinnedFiles(pinned.has(path) ? unpinFile(path) : pinFile(path));

  const selectRow = (row: TableRow, event: ReactMouseEvent) => {
    const additive = event.ctrlKey || event.metaKey;
    const extend = event.shiftKey;
    if (extend && anchor !== null) {
      const from = rows.findIndex((one) => one.path === anchor);
      const to = rows.findIndex((one) => one.path === row.path);
      if (from >= 0 && to >= 0) {
        const [lo, hi] = from < to ? [from, to] : [to, from];
        const range = rows.slice(lo, hi + 1).map((one) => one.path);
        setSelected((current) => new Set(additive ? [...current, ...range] : range));
        collapsedSelection.current = null;
        return;
      }
    }
    if (additive) {
      setSelected((current) => {
        const next = new Set(current);
        if (next.has(row.path)) next.delete(row.path);
        else next.add(row.path);
        return next;
      });
      setAnchor(row.path);
      collapsedSelection.current = null;
      return;
    }
    if (event.detail === 1) {
      collapsedSelection.current =
        selected.has(row.path) && selected.size > 1
          ? { path: row.path, selection: selected }
          : null;
    }
    setSelected(new Set([row.path]));
    setAnchor(row.path);
  };

  /** Right-clicking outside the selection selects that row alone first. */
  const contextRow = (row: TableRow) => {
    if (selected.has(row.path)) return;
    collapsedSelection.current = null;
    setSelected(new Set([row.path]));
    setAnchor(row.path);
  };

  /**
   * A refresh in the sidebar's tree reads the folder again for the tree; when
   * the table is showing that folder — or one below it, which the same refresh
   * reaches — the table reads it again too, rather than staying on the old
   * rows beside a tree that already shows the change.
   */
  const refreshTreeFolder = (path: string) => {
    if (!folder) return;
    const key = folderKey(path);
    const shown = folderKey(folder);
    if (shown === key || underFolder(key, shown)) refresh();
  };

  /** Opens a row: a folder into the page, a workbook (or the selected ones) into tabs. */
  const openRow = (row: TableRow) => {
    if (row.dir) {
      selectFolder(row.path);
      return;
    }
    const collapsed = collapsedSelection.current;
    collapsedSelection.current = null;
    if (collapsed && collapsed.path === row.path) {
      setSelected(collapsed.selection);
      setAnchor(row.path);
      const paths = rows
        .filter((one) => !one.dir && collapsed.selection.has(one.path))
        .map((one) => one.path);
      if (paths.length > 0) {
        onOpenPaths(paths);
        return;
      }
    }
    if (!selected.has(row.path)) {
      setSelected(new Set([row.path]));
      setAnchor(row.path);
      onOpenPaths([row.path]);
      return;
    }
    const paths = rows.filter((one) => !one.dir && selected.has(one.path)).map((one) => one.path);
    onOpenPaths(paths.length > 0 ? paths : [row.path]);
  };

  /** Shows a folder's contents in the table; the tree highlights it too. */
  const showFolder = (path: string) => {
    setFolder(path);
    setQuery("");
    onFolderPicked(path);
  };

  /** Shows a folder the reader picked, recording the move for back/forward. */
  const selectFolder = (path: string) => {
    showFolder(path);
    setTrail((current) => {
      if (current.paths[current.at] === path) return current;
      const paths = [...current.paths.slice(0, current.at + 1), path];
      return { paths, at: paths.length - 1 };
    });
  };

  /** Steps back (`-1`) or forward (`1`) through the folders this page showed. */
  const stepTrail = (delta: number) => {
    const next = trail.at + delta;
    if (next < 0 || next >= trail.paths.length) return;
    showFolder(trail.paths[next]);
    setTrail({ ...trail, at: next });
  };

  /**
   * The mouse's own back and forward buttons, which Windows sends as buttons
   * 3 and 4: they walk the same trail the two buttons do, as a file manager's
   * do. The press is claimed so the webview does not also read it as a move
   * of its own history.
   */
  useEffect(() => {
    if (hidden) return;
    const onMouseDown = (event: MouseEvent) => {
      if (event.button !== 3 && event.button !== 4) return;
      event.preventDefault();
      stepTrail(event.button === 3 ? -1 : 1);
    };
    window.addEventListener("mousedown", onMouseDown);
    return () => window.removeEventListener("mousedown", onMouseDown);
    // The step reads the trail; everything else it closes over is stable.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [trail, hidden]);

  /** Ctrl+A selects every row, Enter opens the selected workbooks. */
  useEffect(() => {
    if (hidden) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.defaultPrevented) return;
      const target = event.target;
      if (
        target instanceof Element &&
        target.closest("input, textarea, [contenteditable], [role='dialog']")
      )
        return;
      if (
        event.key === "Enter" &&
        !event.ctrlKey &&
        !event.metaKey &&
        !event.altKey &&
        !event.shiftKey
      ) {
        if (
          target instanceof Element &&
          target.closest("button, a, select, [role='menu'], [role='menuitem']")
        )
          return;
        const paths = rowsRef.current
          .filter((row) => !row.dir && selectedRef.current.has(row.path))
          .map((row) => row.path);
        if (paths.length === 0) return;
        event.preventDefault();
        onOpenPathsRef.current(paths);
        return;
      }
      if (!(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey) return;
      if (event.key.toLowerCase() !== "a") return;
      const visible = rowsRef.current;
      if (visible.length === 0) return;
      event.preventDefault();
      collapsedSelection.current = null;
      setSelected(new Set(visible.map((row) => row.path)));
      setAnchor(visible[0].path);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [hidden]);

  /** The scrolling list: Ctrl+wheel changes the view there, as Explorer's does. */
  const listRef = useRef<HTMLDivElement>(null);
  /** The box drawn while the left button drags across the list. */
  const marqueeRef = useRef<HTMLDivElement>(null);

  /**
   * A left-button drag across the rows selects every row the box passes over,
   * as Explorer's list does. Ctrl adds the box's rows to the selection instead
   * of replacing it.
   */
  const startMarquee = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;
    const list = listRef.current;
    if (!list) return;
    const box = list.getBoundingClientRect();
    // The native scrollbars are the list's own to drag.
    if (
      event.clientX >= box.left + list.clientWidth ||
      event.clientY >= box.top + list.clientHeight
    )
      return;
    const additive = event.ctrlKey || event.metaKey;
    const drag = {
      pointerId: event.pointerId,
      startX: event.clientX,
      startY: event.clientY,
      dragging: false,
      lastKey: "\u0000",
      base: additive ? new Set(selected) : new Set<string>(),
      rows: Array.from(list.querySelectorAll<HTMLElement>("[data-home-row]")).map((el) => ({
        path: el.dataset.homeRow ?? "",
        rect: el.getBoundingClientRect(),
      })),
    };
    const overlay = marqueeRef.current;
    const swallowClick = (click: MouseEvent) => {
      click.preventDefault();
      click.stopPropagation();
    };
    const onMove = (move: PointerEvent) => {
      if (move.pointerId !== drag.pointerId) return;
      const dx = move.clientX - drag.startX;
      const dy = move.clientY - drag.startY;
      if (!drag.dragging) {
        if (Math.hypot(dx, dy) < 4) return;
        drag.dragging = true;
        collapsedSelection.current = null;
        // The release at the end is a selection gesture, not a click on the
        // row or one of its buttons.
        window.addEventListener("click", swallowClick, { capture: true, once: true });
        try {
          list.setPointerCapture(drag.pointerId);
        } catch {
          // A pointer that has already gone cannot be captured.
        }
      }
      const left = Math.min(drag.startX, move.clientX);
      const right = Math.max(drag.startX, move.clientX);
      const top = Math.min(drag.startY, move.clientY);
      const bottom = Math.max(drag.startY, move.clientY);
      if (overlay) {
        overlay.style.display = "block";
        overlay.style.left = `${left}px`;
        overlay.style.top = `${top}px`;
        overlay.style.width = `${right - left}px`;
        overlay.style.height = `${bottom - top}px`;
      }
      const hit = drag.rows.filter(
        ({ rect }) =>
          rect.right > left && rect.left < right && rect.bottom > top && rect.top < bottom,
      );
      const next = new Set(drag.base);
      for (const row of hit) next.add(row.path);
      const key = [...next].join("\n");
      if (key === drag.lastKey) return;
      drag.lastKey = key;
      setSelected(next);
      if (hit.length > 0) setAnchor(hit[0].path);
    };
    const finish = (up: PointerEvent) => {
      if (up.pointerId !== drag.pointerId) return;
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", finish);
      window.removeEventListener("pointercancel", finish);
      if (overlay) overlay.style.display = "none";
      if (drag.dragging) {
        // Let the release's click be swallowed before taking the listener off.
        window.setTimeout(() => {
          window.removeEventListener("click", swallowClick, { capture: true });
        }, 0);
      }
    };
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", finish);
    window.addEventListener("pointercancel", finish);
  };

  useEffect(() => {
    const el = listRef.current;
    if (!el) return;
    let last = 0;
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey) return;
      event.preventDefault();
      // One notch of a mouse wheel is 100–120px; a trackpad sends many small
      // ones, and each would step the view a size further without this.
      const now = performance.now();
      if (now - last < 160) return;
      last = now;
      setView((current) => {
        const at = HOME_VIEWS.indexOf(current);
        const next = Math.min(HOME_VIEWS.length - 1, Math.max(0, at + (event.deltaY < 0 ? 1 : -1)));
        return HOME_VIEWS[next];
      });
    };
    el.addEventListener("wheel", onWheel, { passive: false });
    return () => el.removeEventListener("wheel", onWheel);
  }, []);

  const forget = (path: string) => {
    setPinnedFiles(unpinFile(path));
    onForgetFile(path);
  };

  /** The rail's and the sidebar's two lists, which also leave any browsed folder. */
  const showList = (next: "recent" | "pinned") => {
    setFolder(null);
    setList(next);
  };

  const emptyLabel = folder
    ? entries.length === 0
      ? t("welcome.emptyFolder")
      : t("welcome.noMatch")
    : base.length === 0
      ? list === "pinned"
        ? t("welcome.noFavorites")
        : t("welcome.noHistory")
      : t("welcome.noMatch");

  /** How big an icon view draws its glyphs. */
  const iconSize = view === "small" ? 16 : view === "medium" ? 32 : 48;

  /** The details size the wheel has climbed to. */
  const rowSize = view === "details" ? "small" : view === "detailsMedium" ? "medium" : "large";

  /** The list size the wheel has climbed to. */
  const listSize = view === "list" ? "small" : view === "listMedium" ? "medium" : "large";

  return (
    <div className="flex h-full w-full">
      <WelcomeSidebar
        collapsed={sidebarCollapsed}
        onCollapse={() => setSidebarCollapsed(true)}
        onExpand={() => setSidebarCollapsed(false)}
        list={list}
        onShowList={showList}
        folder={folder}
        onSelectFolder={selectFolder}
        onOpenRecent={(path) => onOpenPaths([path])}
        width={sidebarWidth}
        onOpenSettings={onOpenSettings}
        onOpenUpdates={onOpenUpdates}
        recentCount={recentFiles.length}
        pinnedCount={pinnedFiles.length}
        updateAvailable={updateAvailable}
        onTreeRefresh={refreshTreeFolder}
      />

      {!sidebarCollapsed && (
        <Hint label={t("app.dragToResize")}>
          <div
            role="separator"
            aria-orientation="vertical"
            aria-label={t("app.resizeFileTree")}
            onPointerDown={onStartSidebarResize}
            className="w-1 shrink-0 cursor-col-resize transition-colors hover:bg-[#107C41]/40"
          />
        </Hint>
      )}

      <main className="flex min-w-0 flex-1 flex-col p-6">
        <WelcomeToolbar
          query={query}
          onQuery={setQuery}
          onOpen={onOpen}
          error={error}
          category={category}
          onCategory={setCategory}
          count={rows.length}
          inFolder={folder !== null}
          view={view}
          onView={setView}
        />

        {folder && (
          <WelcomeCrumbs folder={folder} trail={trail} onStep={stepTrail} onSelect={selectFolder} />
        )}

        {/* The rows scroll, not the page: the search, the tabs and the column
            heads stay put, the way a file manager's list keeps its heads. */}
        <div
          ref={listRef}
          onPointerDown={startMarquee}
          className="mt-2 min-h-0 flex-1 overflow-auto"
        >
          {rows.length === 0 ? (
            <p className="py-12 text-center text-xs text-muted-foreground">{emptyLabel}</p>
          ) : view === "details" || view === "detailsMedium" || view === "detailsLarge" ? (
            <DetailsView
              rows={rows}
              meta={meta}
              gridStyle={gridStyle}
              startColumnDrag={startColumnDrag}
              sort={sort}
              onSort={(key) => setSort((current) => nextHomeSort(current, key))}
              density={rowSize}
              selected={selected}
              onSelect={selectRow}
              onOpen={openRow}
              onContextMenu={contextRow}
              onToggle={togglePinned}
              onForget={forget}
              onRefresh={folder ? refresh : undefined}
            />
          ) : view === "list" || view === "listMedium" || view === "listLarge" ? (
            <ListView
              rows={rows}
              density={listSize}
              selected={selected}
              onSelect={selectRow}
              onOpen={openRow}
              onContextMenu={contextRow}
            />
          ) : (
            <TilesView
              rows={rows}
              iconSize={iconSize}
              selected={selected}
              onSelect={selectRow}
              onOpen={openRow}
              onContextMenu={contextRow}
            />
          )}
        </div>
      </main>
      <div
        ref={marqueeRef}
        aria-hidden
        className="pointer-events-none fixed z-50 border border-[#107C41] bg-[#107C41]/10"
        style={{ display: "none" }}
      />
    </div>
  );
}
