import { invoke } from "@tauri-apps/api/core";
import { revealItemInDir } from "@tauri-apps/plugin-opener";
import {
  AppWindow,
  ArrowUp,
  ChevronRight,
  Clock,
  Copy,
  Ellipsis,
  FileSpreadsheet,
  Folder,
  FolderOpen,
  RotateCw,
  Search,
  Settings,
  SquareArrowOutUpRight,
  Star,
  Trash2,
  X,
} from "lucide-react";
import {
  Fragment,
  useEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type PointerEvent as ReactPointerEvent,
  type ReactNode,
} from "react";
import { useTranslation } from "react-i18next";
import { toast } from "sonner";

import { FileTree } from "@/components/sidebar/FileTree";
import { parentOf } from "@/components/sidebar/FileTreeModel";
import { Hint } from "@/components/shared/Hint";
import { OpenWithMenu } from "@/components/shared/OpenWithMenu";
import { Button } from "@/components/ui/button";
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
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Input } from "@/components/ui/input";
import { copyText } from "@/lib/ui/clipboard";
import { fileInfo, type FileInfo } from "@/lib/data/fileInfo";
import {
  listDirectory,
  readTreeRoots,
  relativeUnderRoots,
  type DirEntry,
} from "@/lib/data/fileTree";
import {
  fileName,
  folderKey,
  folderName,
  pinFile,
  readPinnedFiles,
  unpinFile,
} from "@/lib/data/recent";
import {
  HOME_COLUMN_MAX,
  HOME_COLUMN_MIN,
  readHomeColumns,
  storeHomeColumns,
  type HomeColumns,
} from "@/lib/ui/homeColumns";
import { readWelcomeSpot, storeWelcomeSpot } from "@/lib/ui/welcomeSpot";
import { cn } from "@/lib/ui/utils";

/** The Excel green every live link on the page already uses. */
const LINK = "text-[#107C41]";

/** The extensions the app opens, so "Spreadsheets" can tell them from anything else. */
const WORKBOOK_EXTENSIONS = ["xlsx", "xlsm", "xls", "xlsb", "ods"];

function isWorkbook(path: string): boolean {
  const lower = path.toLowerCase();
  return WORKBOOK_EXTENSIONS.some((ext) => lower.endsWith(`.${ext}`));
}

/** The table's columns: name, location, modified, size, actions. */
const GRID = "grid items-center gap-3";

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
  /** Whether a newer release is waiting; the settings mark says so. */
  updateAvailable: boolean;
}

/** One line of the table, whether it came from a folder or from the history. */
interface TableRow {
  path: string;
  name: string;
  dir: boolean;
  missing: boolean;
  pinned: boolean;
  /** A recent or pinned entry, which can be taken off the page; a folder's cannot. */
  listed: boolean;
}

function sizeLabel(bytes: number | null | undefined): string {
  if (bytes === null || bytes === undefined) return "—";
  if (bytes >= 1_000_000) return `${(bytes / 1_000_000).toFixed(1)} MB`;
  if (bytes >= 1_000) return `${(bytes / 1_000).toFixed(1)} KB`;
  return `${bytes} B`;
}

function dateLabel(
  formatter: Intl.DateTimeFormat,
  milliseconds: number | null | undefined,
): string {
  if (milliseconds === null || milliseconds === undefined) return "—";
  return formatter.format(new Date(milliseconds));
}

/** One of the sidebar's two lists: a clock or a star, its name, and its count. */
function SideItem({
  active,
  icon,
  label,
  count,
  onClick,
}: {
  active: boolean;
  icon: ReactNode;
  label: string;
  count: number;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      onClick={onClick}
      className={cn(
        "flex items-center gap-2 rounded-sm px-2 py-1.5 text-sm transition-colors hover:bg-accent/60",
        active ? "bg-accent/70 font-medium text-foreground" : "text-muted-foreground",
      )}
    >
      {icon}
      <span className="min-w-0 flex-1 truncate text-left">{label}</span>
      <span className="text-[11px] text-muted-foreground">{count}</span>
    </button>
  );
}

/** A column heading, with the drag handle its right edge carries. */
function HeaderCell({
  label,
  column,
  onStart,
}: {
  label: string;
  column: keyof HomeColumns;
  onStart: (column: keyof HomeColumns, event: ReactPointerEvent<HTMLDivElement>) => void;
}) {
  const { t } = useTranslation();
  return (
    <div className="relative flex min-w-0 items-center">
      <span className="truncate">{label}</span>
      <div
        role="separator"
        aria-orientation="vertical"
        aria-label={t("welcome.resizeColumn")}
        title={t("welcome.resizeColumn")}
        onPointerDown={(event) => onStart(column, event)}
        className="absolute top-1/2 -right-1.5 h-3 w-1.5 -translate-y-1/2 cursor-col-resize rounded-full bg-border opacity-0 transition-opacity group-hover/header:opacity-100 hover:bg-[#107C41]/50"
      />
    </div>
  );
}

/**
 * One workbook in the table: what it is called, where it is, when it changed,
 * how big it is, and the two things done to it from here — pin it or take it
 * off the page. The name is the link; the folder gives way when the row runs
 * out, since two workbooks of the same name are told apart by nothing else.
 */
function FileRow({
  path,
  name,
  dir,
  missing,
  pinned,
  listed,
  modified,
  size,
  gridStyle,
  onOpen,
  onEnter,
  onToggle,
  onForget,
  onRefresh,
}: {
  path: string;
  name: string;
  dir: boolean;
  missing: boolean;
  pinned: boolean;
  /** A recent or pinned entry, which carries the quick remove and the menu. */
  listed: boolean;
  modified: string;
  size: string;
  /** The shared column widths, so the header and every row line up. */
  gridStyle: CSSProperties;
  onOpen: (path: string) => void;
  /** A folder row opens into the page rather than into a tab. */
  onEnter: (path: string) => void;
  onToggle: (path: string) => void;
  onForget: (path: string) => void;
  /** Reads the folder the row sits in again; only while browsing one. */
  onRefresh?: () => void;
}) {
  const { t } = useTranslation();
  const pinLabel = t(pinned ? "welcome.unpin" : "welcome.pin", { name });
  const removeLabel = t("toolbar.forget", { name });
  const copy = (text: string) => {
    void copyText(text).then((ok) =>
      ok ? toast.success(t("toast.copied")) : toast.error(t("toast.copyFailed")),
    );
  };
  const copyPath = () => copy(path);
  const copyName = () => copy(name);
  const copyRelative = () => copy(relativeUnderRoots(readTreeRoots(), path) ?? path);
  const open = () => (dir ? onEnter(path) : onOpen(path));
  const reveal = () => void revealItemInDir(path).catch(() => toast.error(t("toast.openFailed")));

  return (
    <ContextMenu>
      <ContextMenuTrigger asChild>
        <div
          className={cn(
            GRID,
            "group border-b border-border/60 px-3 py-1.5 text-xs hover:bg-accent/40",
          )}
          style={gridStyle}
        >
          <button
            type="button"
            onClick={() => (dir ? onEnter(path) : onOpen(path))}
            title={missing ? t("toolbar.missing", { path }) : path}
            className="flex min-w-0 items-center gap-2 text-left"
          >
            {dir ? (
              <Folder className="size-3.5 shrink-0 text-muted-foreground" />
            ) : (
              <FileSpreadsheet
                className={cn("size-3.5 shrink-0", missing ? "text-muted-foreground" : LINK)}
              />
            )}
            <span
              className={cn(
                "truncate",
                missing
                  ? "text-muted-foreground"
                  : dir
                    ? "text-foreground group-hover:underline"
                    : cn(LINK, "group-hover:underline"),
              )}
            >
              {name}
            </span>
          </button>
          <span className="truncate text-muted-foreground" title={dir ? path : folderName(path)}>
            {dir ? t("welcome.folderLabel") : folderName(path) || "—"}
          </span>
          <span className="text-muted-foreground">{modified}</span>
          <span className="text-muted-foreground">{size}</span>
          <div className="flex items-center justify-end gap-1">
            {!dir && (
              <Hint label={pinLabel}>
                <button
                  type="button"
                  onClick={() => onToggle(path)}
                  aria-label={pinLabel}
                  className={cn(
                    "rounded-sm p-1 text-muted-foreground transition-opacity hover:bg-accent hover:text-foreground",
                    pinned ? "opacity-100" : "opacity-0 group-hover:opacity-60",
                  )}
                >
                  <Star className={cn("size-3", pinned && "fill-current text-[#107C41]")} />
                </button>
              </Hint>
            )}
            {!dir && listed && (
              <Hint label={removeLabel}>
                <button
                  type="button"
                  onClick={() => onForget(path)}
                  aria-label={removeLabel}
                  className="rounded-sm p-1 text-muted-foreground opacity-0 transition-opacity hover:bg-accent hover:text-foreground group-hover:opacity-60"
                >
                  <Trash2 className="size-3" />
                </button>
              </Hint>
            )}
            <DropdownMenu>
              <DropdownMenuTrigger asChild>
                <button
                  type="button"
                  aria-label={t("tree.more")}
                  className="rounded-sm p-1 text-muted-foreground transition-colors hover:bg-accent hover:text-foreground"
                >
                  <Ellipsis className="size-3" />
                </button>
              </DropdownMenuTrigger>
              <DropdownMenuContent align="end" className="min-w-40">
                <DropdownMenuItem className="text-xs" onSelect={open}>
                  {t("toolbar.open")}
                </DropdownMenuItem>
                <DropdownMenuItem className="text-xs" onSelect={reveal}>
                  {t("tree.openLocation")}
                </DropdownMenuItem>
                <DropdownMenuItem className="text-xs" onSelect={copyPath}>
                  {t("welcome.copyPath")}
                </DropdownMenuItem>
                {!dir && listed && (
                  <>
                    <DropdownMenuSeparator />
                    <DropdownMenuItem className="text-xs" onSelect={() => onForget(path)}>
                      {removeLabel}
                    </DropdownMenuItem>
                  </>
                )}
              </DropdownMenuContent>
            </DropdownMenu>
          </div>
        </div>
      </ContextMenuTrigger>
      <ContextMenuContent className="min-w-40">
        <ContextMenuItem
          icon={dir ? <Folder className="size-3" /> : <FileSpreadsheet className="size-3" />}
          onSelect={open}
        >
          {t("toolbar.open")}
        </ContextMenuItem>
        {!dir && (
          <ContextMenuItem
            icon={<SquareArrowOutUpRight className="size-3" />}
            onSelect={() =>
              void invoke("open_in_new_window", { path }).catch(() =>
                toast.error(t("toast.openFailed")),
              )
            }
          >
            {t("tree.openInNewWindow")}
          </ContextMenuItem>
        )}
        {onRefresh && (
          <ContextMenuItem icon={<RotateCw className="size-3" />} onSelect={onRefresh}>
            {t("tree.refresh")}
          </ContextMenuItem>
        )}
        {!dir && (
          <OpenWithMenu
            t={t}
            path={path}
            trigger={t("tree.openWith")}
            defaultLabel={t("tree.openWithDefault")}
            icon={<AppWindow className="size-3" />}
          />
        )}
        <ContextMenuSeparator />
        <ContextMenuSub>
          <ContextMenuSubTrigger icon={<Copy className="size-3" />}>
            {t("tree.copy")}
          </ContextMenuSubTrigger>
          <ContextMenuSubContent className="min-w-40">
            {!dir && <ContextMenuItem onSelect={copyName}>{t("tree.copyName")}</ContextMenuItem>}
            <ContextMenuItem onSelect={copyPath}>{t("tree.copyPath")}</ContextMenuItem>
            <ContextMenuItem onSelect={copyRelative}>{t("tree.copyRelativePath")}</ContextMenuItem>
          </ContextMenuSubContent>
        </ContextMenuSub>
        <ContextMenuItem icon={<FolderOpen className="size-3" />} onSelect={reveal}>
          {t("tree.openLocation")}
        </ContextMenuItem>
        {!dir && listed && (
          <>
            <ContextMenuSeparator />
            <ContextMenuItem icon={<X className="size-3" />} onSelect={() => onForget(path)}>
              {removeLabel}
            </ContextMenuItem>
          </>
        )}
      </ContextMenuContent>
    </ContextMenu>
  );
}

/**
 * The search text survives leaving the start page for a workbook and coming
 * back. The page unmounts while a workbook is open, so its own state would go
 * with it; the rows are derived from the query and the lists again.
 */
let lastQuery = "";

/**
 * The start page: the lists and folder tree on the left, the workbooks on the
 * right as a table that can be searched, filtered by format, and sorted by the
 * order they were last opened in.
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
  updateAvailable,
}: WelcomeProps) {
  const { t, i18n } = useTranslation();
  const missing = new Set(missingFiles);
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
  /** Size and modification time, by path; a missing file simply has none. */
  const [meta, setMeta] = useState<Record<string, FileInfo>>({});
  /** The folder the table is showing; null for the recent and pinned lists. */
  const [folder, setFolder] = useState<string | null>(spot.folder);
  /** What that folder holds — its folders and workbooks — newest read wins. */
  const [entries, setEntries] = useState<DirEntry[]>([]);
  /** Bumped to read the folder again, which the row menu's Refresh does. */
  const [refreshKey, setRefreshKey] = useState(0);

  /** Remembers the page's place, so a workbook opened from it comes back here. */
  useEffect(() => {
    storeWelcomeSpot({ list, folder });
  }, [list, folder]);

  // A folder restored from the last visit is also where the next open dialog
  // should start, without the reader having to pick it again.
  useEffect(() => {
    if (spot.folder) onFolderPicked(spot.folder);
  }, [spot.folder, onFolderPicked]);
  /** The table's column widths, dragged at the header and kept between runs. */
  const [widths, setWidths] = useState(readHomeColumns);
  const [draggingColumn, setDraggingColumn] = useState<keyof HomeColumns | null>(null);
  const dragStart = useRef<{ x: number; width: number } | null>(null);

  useEffect(() => {
    storeHomeColumns(widths);
  }, [widths]);

  useEffect(() => {
    if (!draggingColumn) return;
    const move = (event: PointerEvent) => {
      const start = dragStart.current;
      if (!start) return;
      const width = Math.min(
        HOME_COLUMN_MAX,
        Math.max(HOME_COLUMN_MIN[draggingColumn], start.width + event.clientX - start.x),
      );
      setWidths((current) => ({ ...current, [draggingColumn]: width }));
    };
    const stop = () => setDraggingColumn(null);
    const { cursor, userSelect } = document.body.style;
    document.body.style.cursor = "col-resize";
    document.body.style.userSelect = "none";
    window.addEventListener("pointermove", move);
    window.addEventListener("pointerup", stop);
    window.addEventListener("pointercancel", stop);
    return () => {
      document.body.style.cursor = cursor;
      document.body.style.userSelect = userSelect;
      window.removeEventListener("pointermove", move);
      window.removeEventListener("pointerup", stop);
      window.removeEventListener("pointercancel", stop);
    };
  }, [draggingColumn]);

  const startColumnDrag = (column: keyof HomeColumns, event: ReactPointerEvent<HTMLDivElement>) => {
    event.preventDefault();
    dragStart.current = { x: event.clientX, width: widths[column] };
    setDraggingColumn(column);
  };

  const gridStyle: CSSProperties = {
    gridTemplateColumns: `${widths.name}px ${widths.location}px ${widths.modified}px ${widths.size}px minmax(3.5rem, 1fr)`,
  };

  const paths = useMemo(
    () => [...new Set([...recentFiles, ...pinnedFiles, ...entries.map((entry) => entry.path)])],
    [recentFiles, pinnedFiles, entries],
  );

  useEffect(() => {
    if (!folder) {
      setEntries([]);
      return;
    }
    let cancelled = false;
    void listDirectory(folder)
      .then((rows) => {
        if (!cancelled) setEntries(rows);
      })
      .catch(() => {
        if (!cancelled) setEntries([]);
      });
    return () => {
      cancelled = true;
    };
  }, [folder, refreshKey]);
  useEffect(() => {
    let cancelled = false;
    if (paths.length === 0) {
      setMeta({});
      return;
    }
    void fileInfo(paths)
      .then((rows) => {
        if (cancelled) return;
        setMeta(Object.fromEntries(rows.map((row) => [row.path, row])));
      })
      .catch(() => {
        // The size and date columns stay empty; everything else works.
      });
    return () => {
      cancelled = true;
    };
  }, [paths]);

  const dateFormat = useMemo(
    () =>
      new Intl.DateTimeFormat(i18n.language, { year: "numeric", month: "short", day: "numeric" }),
    [i18n.language],
  );

  const togglePinned = (path: string) =>
    setPinnedFiles(pinned.has(path) ? unpinFile(path) : pinFile(path));

  /** Shows a folder's contents in the table; the tree highlights it too. */
  const selectFolder = (path: string) => {
    setFolder(path);
    setQuery("");
    onFolderPicked(path);
  };

  const forget = (path: string) => {
    setPinnedFiles(unpinFile(path));
    onForgetFile(path);
  };

  const base = list === "pinned" ? pinnedFiles : recentFiles;
  const needle = query.trim().toLowerCase();
  const rows: TableRow[] = folder
    ? entries
        .filter((entry) => category === "all" || !entry.dir)
        .filter(
          (entry) =>
            !needle ||
            entry.name.toLowerCase().includes(needle) ||
            entry.path.toLowerCase().includes(needle),
        )
        .map((entry) => ({
          path: entry.path,
          name: entry.name,
          dir: entry.dir,
          missing: false,
          pinned: false,
          listed: false,
        }))
    : base
        .filter((path) => category === "all" || isWorkbook(path))
        .filter(
          (path) =>
            !needle ||
            fileName(path).toLowerCase().includes(needle) ||
            path.toLowerCase().includes(needle),
        )
        .map((path) => ({
          path,
          name: fileName(path),
          dir: false,
          missing: missing.has(path),
          pinned: pinned.has(path),
          listed: true,
        }));
  const emptyLabel = folder
    ? entries.length === 0
      ? t("welcome.emptyFolder")
      : t("welcome.noMatch")
    : base.length === 0
      ? list === "pinned"
        ? t("welcome.noFavorites")
        : t("welcome.noHistory")
      : t("welcome.noMatch");

  /**
   * The folder being browsed as crumbs from the tree root it sits under, plus
   * the parent an Up button would step to. A folder outside every root has a
   * single crumb and nowhere to go up — the tree it came from no longer
   * contains it.
   */
  const browsing = folder
    ? (() => {
        const root = readTreeRoots().find((one) => relativeUnderRoots([one], folder) !== null);
        if (!root) {
          return { crumbs: [{ path: folder, name: fileName(folder) }], up: null };
        }
        const sep = folder.includes("\\") ? "\\" : "/";
        // At the root itself, `relativeUnderRoots` answers with the root's own
        // name rather than nothing, which would make a second crumb of it.
        const atRoot = folderKey(folder) === folderKey(root);
        const relative = atRoot ? "" : (relativeUnderRoots([root], folder) ?? "");
        const crumbs = [{ path: root, name: fileName(root) }];
        let at = root;
        for (const part of relative.split(/[\\/]/).filter(Boolean)) {
          at = `${at.replace(/[\\/]+$/, "")}${sep}${part}`;
          crumbs.push({ path: at, name: part });
        }
        const parent = parentOf(folder);
        const up = !atRoot && relativeUnderRoots([root], parent) !== null ? parent : null;
        return { crumbs, up };
      })()
    : null;

  return (
    <div className="flex h-full w-full">
      <aside
        className="flex shrink-0 flex-col border-r border-border bg-sidebar"
        style={{ width: sidebarWidth }}
      >
        <div className="flex items-center gap-2 px-3 py-2.5">
          <FileSpreadsheet className="size-4 text-muted-foreground/70" />
          <span className="text-sm font-semibold">SheetLens</span>
        </div>
        <nav className="flex flex-col gap-0.5 px-2 pb-2">
          <SideItem
            active={folder === null && list === "recent"}
            icon={<Clock className="size-3.5" />}
            label={t("welcome.recent")}
            count={recentFiles.length}
            onClick={() => {
              setFolder(null);
              setList("recent");
            }}
          />
          <SideItem
            active={folder === null && list === "pinned"}
            icon={<Star className="size-3.5" />}
            label={t("welcome.favorites")}
            count={pinnedFiles.length}
            onClick={() => {
              setFolder(null);
              setList("pinned");
            }}
          />
        </nav>
        {treeShown && (
          <div className="flex min-h-0 flex-1 flex-col border-t border-border pt-1">
            <FileTree
              currentPath={null}
              onOpenFile={onOpenRecent}
              onSelectFolder={selectFolder}
              selectedPath={folder}
              hideFiles
            />
          </div>
        )}
        {/* The foot of the column: the app's own row, opening the settings —
            the way WPS keeps its account strip at the foot of its sidebar. */}
        <div className="mt-auto border-t border-border p-2">
          <button
            type="button"
            aria-label={t("settings.title")}
            onClick={onOpenSettings}
            className="flex w-full items-center gap-2 rounded-sm px-2 py-1.5 text-left text-xs text-muted-foreground transition-colors hover:bg-accent/60 hover:text-foreground"
          >
            <span className="flex size-5 shrink-0 items-center justify-center rounded-full bg-[#107C41] text-white">
              <FileSpreadsheet className="size-3" />
            </span>
            <span className="min-w-0 flex-1 truncate font-medium">SheetLens</span>
            <span className="relative shrink-0">
              <Settings className="size-3.5 opacity-60" />
              {/* A waiting release says so here, where the settings page is
                  reached — the update check lives on its About page. */}
              {updateAvailable && (
                <span className="absolute -top-0.5 -right-0.5 size-1.5 rounded-full bg-[#107C41]" />
              )}
            </span>
          </button>
        </div>
      </aside>

      <Hint label={t("app.dragToResize")}>
        <div
          role="separator"
          aria-orientation="vertical"
          aria-label={t("app.resizeFileTree")}
          onPointerDown={onStartSidebarResize}
          className="w-1 shrink-0 cursor-col-resize transition-colors hover:bg-[#107C41]/40"
        />
      </Hint>

      <main className="flex min-w-0 flex-1 flex-col p-6">
        <div className="flex items-center gap-2">
          <div className="relative w-full max-w-sm">
            <Search className="pointer-events-none absolute top-1/2 left-1.5 size-3 -translate-y-1/2 text-muted-foreground" />
            <Input
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              placeholder={t("welcome.searchFiles")}
              aria-label={t("welcome.searchFiles")}
              className="h-7 pr-7 pl-6 text-xs"
            />
            {query && (
              <button
                type="button"
                aria-label={t("welcome.clearSearch")}
                onClick={() => setQuery("")}
                className="absolute top-1/2 right-1 -translate-y-1/2 rounded-sm p-0.5 text-muted-foreground hover:bg-accent hover:text-foreground"
              >
                <X className="size-3" />
              </button>
            )}
          </div>
          <Button size="sm" className="ml-auto h-7 gap-1.5 text-xs" onClick={onOpen}>
            <FolderOpen className="size-3.5" />
            {t("welcome.open")}
          </Button>
        </div>

        {error && (
          <p className="mt-2 max-w-md rounded-sm bg-destructive/10 px-2 py-1 text-[11px] text-destructive">
            {error}
          </p>
        )}

        <div className="mt-4 flex flex-wrap items-center gap-1">
          {(["all", "sheet"] as const).map((value) => (
            <button
              key={value}
              type="button"
              onClick={() => setCategory(value)}
              className={cn(
                "rounded-sm px-2 py-1 text-xs transition-colors",
                category === value
                  ? "bg-accent/70 font-medium text-foreground"
                  : "text-muted-foreground hover:bg-accent/40",
              )}
            >
              {value === "all" ? t("welcome.all") : t("welcome.sheets")}
            </button>
          ))}
          <span className="ml-auto text-[11px] text-muted-foreground">
            {folder
              ? t("welcome.itemCount", { count: rows.length })
              : t("welcome.fileCount", { count: rows.length })}
          </span>
        </div>

        {browsing && (
          <div className="mt-2 flex min-w-0 items-center gap-0.5 text-xs text-muted-foreground">
            <Hint label={t("welcome.up")}>
              <Button
                size="sm"
                variant="ghost"
                className="h-6 w-6 shrink-0 p-0"
                aria-label={t("welcome.up")}
                disabled={browsing.up === null}
                onClick={() => {
                  if (browsing.up) selectFolder(browsing.up);
                }}
              >
                <ArrowUp className="size-3.5" />
              </Button>
            </Hint>
            <div className="flex min-w-0 items-center gap-0.5 overflow-hidden">
              {browsing.crumbs.map((crumb, index) => (
                <Fragment key={crumb.path}>
                  {index > 0 && <ChevronRight className="size-3 shrink-0 opacity-50" />}
                  <button
                    type="button"
                    onClick={() => selectFolder(crumb.path)}
                    className={cn(
                      "min-w-0 truncate rounded-sm px-1 py-0.5 hover:bg-accent/60 hover:text-foreground",
                      index === browsing.crumbs.length - 1 &&
                        "shrink-0 font-medium text-foreground",
                    )}
                  >
                    {crumb.name}
                  </button>
                </Fragment>
              ))}
            </div>
          </div>
        )}

        {/* The rows scroll, not the page: the search, the tabs and the column
            heads stay put, the way a file manager's list keeps its heads. */}
        <div className="mt-2 min-h-0 flex-1 overflow-auto">
          <div
            className={cn(
              GRID,
              "group/header sticky top-0 z-10 border-b border-border bg-background px-3 py-1.5 text-[10px] tracking-wide text-muted-foreground uppercase",
            )}
            style={gridStyle}
          >
            <HeaderCell label={t("welcome.name")} column="name" onStart={startColumnDrag} />
            <HeaderCell label={t("welcome.location")} column="location" onStart={startColumnDrag} />
            <HeaderCell label={t("welcome.modified")} column="modified" onStart={startColumnDrag} />
            <HeaderCell label={t("welcome.size")} column="size" onStart={startColumnDrag} />
            <span />
          </div>

          {rows.length === 0 ? (
            <p className="py-12 text-center text-xs text-muted-foreground">{emptyLabel}</p>
          ) : (
            rows.map((row) => (
              <FileRow
                key={row.path}
                path={row.path}
                name={row.name}
                dir={row.dir}
                missing={row.missing}
                pinned={row.pinned}
                listed={row.listed}
                modified={dateLabel(dateFormat, meta[row.path]?.modified)}
                size={row.dir ? "—" : sizeLabel(meta[row.path]?.size)}
                gridStyle={gridStyle}
                onOpen={onOpenRecent}
                onEnter={selectFolder}
                onToggle={togglePinned}
                onForget={forget}
                onRefresh={folder ? () => setRefreshKey((key) => key + 1) : undefined}
              />
            ))
          )}
        </div>
      </main>
    </div>
  );
}
