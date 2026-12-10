import { invoke } from "@tauri-apps/api/core";
import { revealItemInDir } from "@tauri-apps/plugin-opener";
import {
  AppWindow,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ChevronRight,
  Clock,
  Copy,
  Ellipsis,
  FileSpreadsheet,
  Folder,
  FolderOpen,
  FolderTree,
  Grid2x2,
  List,
  PanelLeftClose,
  PanelLeftOpen,
  RotateCw,
  Rows3,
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
  DropdownMenuRadioGroup,
  DropdownMenuRadioItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Input } from "@/components/ui/input";
import { Popover, PopoverContent, PopoverTrigger } from "@/components/ui/popover";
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
import {
  HOME_VIEW_MENU,
  HOME_VIEWS,
  readHomeView,
  storeHomeView,
  viewMenuOf,
  type HomeView,
  type HomeViewMenu,
} from "@/lib/ui/homeView";
import { readHomeSidebarCollapsed, storeHomeSidebarCollapsed } from "@/lib/ui/homeSidebar";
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
  selected,
  onSelect,
  density,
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
  /** The row a click last landed on; a double click opens it. */
  selected: boolean;
  onSelect: () => void;
  /** The details size the Ctrl+wheel has climbed to. */
  density: "small" | "medium" | "large";
}) {
  const { t } = useTranslation();
  const spacing =
    density === "small"
      ? "py-1 text-[12px]"
      : density === "large"
        ? "py-2 text-[14px]"
        : "py-1.5 text-[13px]";
  const glyph = density === "small" ? 14 : density === "large" ? 18 : 16;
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
            "group border-b border-border/60 px-3",
            spacing,
            selected ? "bg-accent/60" : "hover:bg-accent/40",
          )}
          style={gridStyle}
          onClick={onSelect}
          onDoubleClick={open}
        >
          <button
            type="button"
            onClick={(event) => {
              event.stopPropagation();
              // A keyboard activation is a click with no pointer behind it:
              // Enter opens, a single mouse click only selects, as Explorer's do.
              if (event.detail === 0) open();
              else onSelect();
            }}
            title={missing ? t("toolbar.missing", { path }) : path}
            className="flex min-w-0 items-center gap-2 text-left"
          >
            <FileGlyph dir={dir} missing={missing} size={glyph} />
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
                  onClick={(event) => {
                    event.stopPropagation();
                    onToggle(path);
                  }}
                  onDoubleClick={(event) => event.stopPropagation()}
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
                  onClick={(event) => {
                    event.stopPropagation();
                    onForget(path);
                  }}
                  onDoubleClick={(event) => event.stopPropagation()}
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
                  onClick={(event) => event.stopPropagation()}
                  onDoubleClick={(event) => event.stopPropagation()}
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

const VIEW_LABELS = {
  details: "welcome.viewDetails",
  list: "welcome.viewList",
  small: "welcome.viewSmall",
  medium: "welcome.viewMedium",
  large: "welcome.viewLarge",
} as const satisfies Record<HomeViewMenu, string>;

/** A file or folder's glyph, at the size the view asks for. */
function FileGlyph({ dir, missing, size }: { dir: boolean; missing: boolean; size: number }) {
  return dir ? (
    <Folder className="shrink-0 text-muted-foreground" size={size} aria-hidden />
  ) : (
    <FileSpreadsheet
      className={cn("shrink-0", missing ? "text-muted-foreground" : LINK)}
      size={size}
      aria-hidden
    />
  );
}

/** A row of the compact list view: the glyph and the name, in columns. */
function FileListEntry({
  row,
  density,
  selected,
  onSelect,
  onOpen,
}: {
  row: TableRow;
  density: "small" | "medium" | "large";
  selected: boolean;
  onSelect: () => void;
  onOpen: () => void;
}) {
  const spacing =
    density === "small"
      ? "py-0.5 text-[12px]"
      : density === "large"
        ? "py-1.5 text-[14px]"
        : "py-1 text-[13px]";
  const glyph = density === "small" ? 14 : density === "large" ? 18 : 16;
  return (
    <div
      role="option"
      aria-selected={selected}
      title={row.path}
      onClick={onSelect}
      onDoubleClick={onOpen}
      className={cn(
        "flex min-w-0 items-center gap-1.5 rounded-sm px-1.5",
        spacing,
        selected ? "bg-accent/60" : "hover:bg-accent/40",
      )}
    >
      <FileGlyph dir={row.dir} missing={row.missing} size={glyph} />
      <span className={cn("truncate", row.missing && "text-muted-foreground")}>{row.name}</span>
    </div>
  );
}

/** One item of an icon view: the glyph over its name, double-click to open. */
function FileTile({
  row,
  iconSize,
  selected,
  onSelect,
  onOpen,
}: {
  row: TableRow;
  iconSize: number;
  selected: boolean;
  onSelect: () => void;
  onOpen: () => void;
}) {
  return (
    <div
      role="option"
      aria-selected={selected}
      title={row.path}
      onClick={onSelect}
      onDoubleClick={onOpen}
      className={cn(
        "flex min-w-0 flex-col items-center gap-1.5 rounded-sm px-2 py-2 text-center",
        selected ? "bg-accent/60" : "hover:bg-accent/40",
      )}
    >
      <span className="flex h-12 items-center justify-center">
        <FileGlyph dir={row.dir} missing={row.missing} size={iconSize} />
      </span>
      <span
        className={cn(
          "line-clamp-2 w-full text-[11px] leading-tight break-words",
          row.missing ? "text-muted-foreground" : "text-foreground",
        )}
      >
        {row.name}
      </span>
    </div>
  );
}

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
  /**
   * The folders this page has shown and where in that run the table stands.
   * The back and forward buttons walk it the way a file manager's do; going
   * to a new folder drops whatever lay ahead.
   */
  const [trail, setTrail] = useState<{ paths: string[]; at: number }>(() =>
    spot.folder ? { paths: [spot.folder], at: 0 } : { paths: [], at: -1 },
  );
  /** The row a click last landed on, as Explorer keeps one; a double click opens it. */
  const [selected, setSelected] = useState<string | null>(null);
  useEffect(() => setSelected(null), [folder, list]);
  /** How the list is drawn: the details table, a compact list, or icons. */
  const [view, setView] = useState<HomeView>(readHomeView);
  useEffect(() => storeHomeView(view), [view]);
  /** Whether the sidebar is folded away to its icon rail. */
  const [sidebarCollapsed, setSidebarCollapsed] = useState(readHomeSidebarCollapsed);
  useEffect(() => storeHomeSidebarCollapsed(sidebarCollapsed), [sidebarCollapsed]);
  /**
   * The rail's file-tree flyout: the icon opens the tree beside itself, like a
   * submenu, rather than unfolding the whole sidebar.
   */
  const [treeOpen, setTreeOpen] = useState(false);
  const treeClose = useRef<number | null>(null);
  const openTree = () => {
    if (treeClose.current !== null) window.clearTimeout(treeClose.current);
    setTreeOpen(true);
  };
  const scheduleTreeClose = () => {
    if (treeClose.current !== null) window.clearTimeout(treeClose.current);
    treeClose.current = window.setTimeout(() => setTreeOpen(false), 220);
  };
  useEffect(
    () => () => {
      if (treeClose.current !== null) window.clearTimeout(treeClose.current);
    },
    [],
  );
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

  /** How big an icon view draws its glyphs. */
  const iconSize = view === "small" ? 16 : view === "medium" ? 32 : 48;

  /** The details size the wheel has climbed to. */
  const rowSize = view === "details" ? "small" : view === "detailsMedium" ? "medium" : "large";

  /** The list size the wheel has climbed to. */
  const listSize = view === "list" ? "small" : view === "listMedium" ? "medium" : "large";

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
      {sidebarCollapsed ? (
        <aside className="flex w-12 shrink-0 flex-col items-center gap-1 border-r border-border bg-sidebar py-2">
          <Hint label={t("welcome.expandSidebar")}>
            <Button
              size="sm"
              variant="ghost"
              className="h-7 w-7 p-0"
              aria-label={t("welcome.expandSidebar")}
              onClick={() => setSidebarCollapsed(false)}
            >
              <PanelLeftOpen className="size-3.5" />
            </Button>
          </Hint>
          <span aria-hidden className="my-1 h-px w-6 shrink-0 bg-border" />
          <Hint label={t("welcome.recent")}>
            <Button
              size="sm"
              variant={folder === null && list === "recent" ? "secondary" : "ghost"}
              className="h-8 w-8 p-0"
              aria-label={t("welcome.recent")}
              onClick={() => {
                setFolder(null);
                setList("recent");
              }}
            >
              <Clock className="size-4" />
            </Button>
          </Hint>
          <Hint label={t("welcome.favorites")}>
            <Button
              size="sm"
              variant={folder === null && list === "pinned" ? "secondary" : "ghost"}
              className="h-8 w-8 p-0"
              aria-label={t("welcome.favorites")}
              onClick={() => {
                setFolder(null);
                setList("pinned");
              }}
            >
              <Star className="size-4" />
            </Button>
          </Hint>
          <Popover open={treeOpen} onOpenChange={setTreeOpen}>
            <Hint label={t("tree.title")}>
              <PopoverTrigger asChild>
                <Button
                  size="sm"
                  variant="ghost"
                  className="h-8 w-8 p-0"
                  aria-label={t("tree.title")}
                  aria-pressed={treeOpen}
                  onPointerEnter={openTree}
                  onPointerLeave={scheduleTreeClose}
                >
                  <FolderTree className="size-4" />
                </Button>
              </PopoverTrigger>
            </Hint>
            <PopoverContent
              side="right"
              align="start"
              sideOffset={8}
              className="h-[min(28rem,70vh)] w-72 p-0"
              onOpenAutoFocus={(event) => event.preventDefault()}
              onPointerEnter={openTree}
              onPointerLeave={scheduleTreeClose}
            >
              <div className="flex h-full min-h-0 flex-col p-2">
                <FileTree
                  currentPath={null}
                  onOpenFile={onOpenRecent}
                  onSelectFolder={(path) => {
                    selectFolder(path);
                    setTreeOpen(false);
                  }}
                  selectedPath={folder}
                  hideFiles
                />
              </div>
            </PopoverContent>
          </Popover>
          <div className="mt-auto">
            <Hint label={t("settings.title")}>
              <Button
                size="sm"
                variant="ghost"
                className="h-8 w-8 p-0"
                aria-label={t("settings.title")}
                onClick={onOpenSettings}
              >
                <Settings className="size-4" />
              </Button>
            </Hint>
          </div>
        </aside>
      ) : (
        <aside
          className="flex shrink-0 flex-col border-r border-border bg-sidebar"
          style={{ width: sidebarWidth }}
        >
          <div className="flex items-center gap-2 px-3 py-2.5">
            <FileSpreadsheet className="size-4 text-muted-foreground/70" />
            <span className="text-sm font-semibold">SheetLens</span>
            <Hint label={t("welcome.collapseSidebar")}>
              <Button
                size="sm"
                variant="ghost"
                className="mt-0 ml-auto h-6 w-6 p-0"
                aria-label={t("welcome.collapseSidebar")}
                onClick={() => setSidebarCollapsed(true)}
              >
                <PanelLeftClose className="size-3.5" />
              </Button>
            </Hint>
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
      )}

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
          <div className="ml-auto flex items-center gap-1">
            <span className="text-[11px] text-muted-foreground">
              {folder
                ? t("welcome.itemCount", { count: rows.length })
                : t("welcome.fileCount", { count: rows.length })}
            </span>
            <DropdownMenu>
              <Hint label={t("welcome.view")}>
                <DropdownMenuTrigger asChild>
                  <Button
                    size="sm"
                    variant="ghost"
                    className="h-6 w-6 shrink-0 p-0"
                    aria-label={t("welcome.view")}
                  >
                    {viewMenuOf(view) === "details" ? (
                      <Rows3 className="size-3.5" />
                    ) : viewMenuOf(view) === "list" ? (
                      <List className="size-3.5" />
                    ) : (
                      <Grid2x2 className="size-3.5" />
                    )}
                  </Button>
                </DropdownMenuTrigger>
              </Hint>
              <DropdownMenuContent align="end" className="min-w-40">
                <DropdownMenuRadioGroup
                  value={viewMenuOf(view)}
                  onValueChange={(value) => setView(value as HomeView)}
                >
                  {HOME_VIEW_MENU.map((item) => (
                    <DropdownMenuRadioItem key={item} className="text-xs" value={item}>
                      {t(VIEW_LABELS[item])}
                    </DropdownMenuRadioItem>
                  ))}
                </DropdownMenuRadioGroup>
              </DropdownMenuContent>
            </DropdownMenu>
          </div>
        </div>

        {browsing && (
          <div className="mt-2 flex min-w-0 items-center gap-0.5 text-xs text-muted-foreground">
            <Hint label={t("welcome.back")}>
              <Button
                size="sm"
                variant="ghost"
                className="h-6 w-6 shrink-0 p-0"
                aria-label={t("welcome.back")}
                disabled={trail.at <= 0}
                onClick={() => stepTrail(-1)}
              >
                <ArrowLeft className="size-3.5" />
              </Button>
            </Hint>
            <Hint label={t("welcome.forward")}>
              <Button
                size="sm"
                variant="ghost"
                className="h-6 w-6 shrink-0 p-0"
                aria-label={t("welcome.forward")}
                disabled={trail.at >= trail.paths.length - 1}
                onClick={() => stepTrail(1)}
              >
                <ArrowRight className="size-3.5" />
              </Button>
            </Hint>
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
        <div ref={listRef} className="mt-2 min-h-0 flex-1 overflow-auto">
          {rows.length === 0 ? (
            <p className="py-12 text-center text-xs text-muted-foreground">{emptyLabel}</p>
          ) : view === "details" || view === "detailsMedium" || view === "detailsLarge" ? (
            <>
              <div
                className={cn(
                  GRID,
                  "group/header sticky top-0 z-10 border-b border-border bg-background px-3 py-1.5 text-[10px] tracking-wide text-muted-foreground uppercase",
                )}
                style={gridStyle}
              >
                <HeaderCell label={t("welcome.name")} column="name" onStart={startColumnDrag} />
                <HeaderCell
                  label={t("welcome.location")}
                  column="location"
                  onStart={startColumnDrag}
                />
                <HeaderCell
                  label={t("welcome.modified")}
                  column="modified"
                  onStart={startColumnDrag}
                />
                <HeaderCell label={t("welcome.size")} column="size" onStart={startColumnDrag} />
                <span />
              </div>

              {rows.map((row) => (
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
                  selected={selected === row.path}
                  onSelect={() => setSelected(row.path)}
                  density={rowSize}
                />
              ))}
            </>
          ) : view === "list" || view === "listMedium" || view === "listLarge" ? (
            <div className="grid grid-cols-[repeat(auto-fill,minmax(200px,1fr))] gap-x-3 gap-y-0.5 pb-3">
              {rows.map((row) => (
                <FileListEntry
                  key={row.path}
                  row={row}
                  density={listSize}
                  selected={selected === row.path}
                  onSelect={() => setSelected(row.path)}
                  onOpen={() => openRow(row)}
                />
              ))}
            </div>
          ) : (
            <div
              className="grid gap-1 pb-3"
              style={{ gridTemplateColumns: `repeat(auto-fill, minmax(${iconSize + 64}px, 1fr))` }}
            >
              {rows.map((row) => (
                <FileTile
                  key={row.path}
                  row={row}
                  iconSize={iconSize}
                  selected={selected === row.path}
                  onSelect={() => setSelected(row.path)}
                  onOpen={() => openRow(row)}
                />
              ))}
            </div>
          )}
        </div>
      </main>
    </div>
  );
}
