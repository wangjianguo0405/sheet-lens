import { useEffect, useRef, useState, type PointerEvent as ReactPointerEvent } from "react";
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
  onOpenRecent: (path: string) => void;
  /** A folder picked in the page's tree, which the app's open dialogs start in. */
  onFolderPicked: (path: string) => void;
  error: string | null;
  /** Whether the sidebar draws the folder tree. */
  treeShown: boolean;
  /** The sidebar's width, shared with the workbook's file tree panel. */
  sidebarWidth: number;
  onStartSidebarResize: (event: ReactPointerEvent<HTMLDivElement>) => void;
  /** Opens the settings page from the sidebar's foot, as WPS keeps its own. */
  onOpenSettings: () => void;
  /** Opens the update management section from the sidebar's update mark. */
  onOpenUpdates: () => void;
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
  onOpenRecent,
  onFolderPicked,
  error,
  treeShown,
  sidebarWidth,
  onStartSidebarResize,
  onOpenSettings,
  onOpenUpdates,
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
  /** The row a click last landed on, as Explorer keeps one; a double click opens it. */
  const [selected, setSelected] = useState<string | null>(null);
  useEffect(() => setSelected(null), [folder, list]);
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

  const togglePinned = (path: string) =>
    setPinnedFiles(pinned.has(path) ? unpinFile(path) : pinFile(path));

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

  /** Opens a row: a folder into the page, a workbook into a tab. */
  const openRow = (row: TableRow) => {
    if (row.dir) selectFolder(row.path);
    else onOpenRecent(row.path);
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
    const onMouseDown = (event: MouseEvent) => {
      if (event.button !== 3 && event.button !== 4) return;
      event.preventDefault();
      stepTrail(event.button === 3 ? -1 : 1);
    };
    window.addEventListener("mousedown", onMouseDown);
    return () => window.removeEventListener("mousedown", onMouseDown);
    // The step reads the trail; everything else it closes over is stable.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [trail]);

  /** The scrolling list: Ctrl+wheel changes the view there, as Explorer's does. */
  const listRef = useRef<HTMLDivElement>(null);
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
        onOpenRecent={onOpenRecent}
        treeShown={treeShown}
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
        <div ref={listRef} className="mt-2 min-h-0 flex-1 overflow-auto">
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
              onSelect={setSelected}
              onOpen={onOpenRecent}
              onEnter={selectFolder}
              onToggle={togglePinned}
              onForget={forget}
              onRefresh={folder ? refresh : undefined}
            />
          ) : view === "list" || view === "listMedium" || view === "listLarge" ? (
            <ListView
              rows={rows}
              density={listSize}
              selected={selected}
              onSelect={setSelected}
              onOpen={openRow}
            />
          ) : (
            <TilesView
              rows={rows}
              iconSize={iconSize}
              selected={selected}
              onSelect={setSelected}
              onOpen={openRow}
            />
          )}
        </div>
      </main>
    </div>
  );
}
