import { invoke } from "@tauri-apps/api/core";
import { revealItemInDir } from "@tauri-apps/plugin-opener";
import {
  AppWindow,
  ChevronDown,
  ChevronUp,
  Copy,
  Ellipsis,
  FileSpreadsheet,
  Folder,
  FolderOpen,
  RotateCw,
  SquareArrowOutUpRight,
  Star,
  Trash2,
  X,
} from "lucide-react";
import {
  type CSSProperties,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { useTranslation } from "react-i18next";
import { toast } from "sonner";

import { OpenWithMenu } from "@/components/shared/OpenWithMenu";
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
import { Hint } from "@/components/shared/Hint";
import { copyText } from "@/lib/ui/clipboard";
import { readTreeRoots, relativeUnderRoots } from "@/lib/data/fileTree";
import { folderName } from "@/lib/data/recent";
import type { HomeColumns } from "@/lib/ui/homeColumns";
import type { TableRow } from "@/hooks/app/useHomeEntries";
import type { HomeSort, HomeSortKey } from "@/lib/ui/homeSort";
import { cn } from "@/lib/ui/utils";

/** The Excel green every live link on the page already uses. */
const LINK = "text-[#107C41]";

/** The table's columns: name, location, modified, size, actions. */
export const GRID = "grid items-center gap-3";

export function sizeLabel(bytes: number | null | undefined): string {
  if (bytes === null || bytes === undefined) return "—";
  if (bytes >= 1_000_000) return `${(bytes / 1_000_000).toFixed(1)} MB`;
  if (bytes >= 1_000) return `${(bytes / 1_000).toFixed(1)} KB`;
  return `${bytes} B`;
}

export function dateLabel(
  formatter: Intl.DateTimeFormat,
  milliseconds: number | null | undefined,
): string {
  if (milliseconds === null || milliseconds === undefined) return "—";
  return formatter.format(new Date(milliseconds));
}

/** A file or folder's glyph, at the size the view asks for. */
export function FileGlyph({
  dir,
  missing,
  size,
}: {
  dir: boolean;
  missing: boolean;
  size: number;
}) {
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

/**
 * A column heading: clicking it sorts the table by that column, and clicking
 * the sorted one again turns its arrow round, as Explorer's heads do. The name
 * stays left-aligned and the arrow sits in the middle of the column, so the
 * two never shove each other about. The drag handle on the right edge sizes
 * the column instead.
 */
export function HeaderCell({
  label,
  column,
  sort,
  onSort,
  onStart,
}: {
  label: string;
  column: HomeSortKey;
  sort: HomeSort;
  onSort: (column: HomeSortKey) => void;
  onStart: (column: keyof HomeColumns, event: ReactPointerEvent<HTMLDivElement>) => void;
}) {
  const { t } = useTranslation();
  const active = sort.key === column;
  return (
    <div
      role="columnheader"
      aria-sort={active ? (sort.desc ? "descending" : "ascending") : "none"}
      className="relative flex min-w-0 items-center"
    >
      <button
        type="button"
        onClick={() => onSort(column)}
        className="flex min-w-0 flex-1 cursor-pointer items-center gap-0.5 pr-3 text-left hover:text-foreground"
      >
        {/* A long name stops before the middle, where the arrow sits. */}
        <span className={cn("truncate", active && "max-w-[calc(50%_-_0.5rem)]")}>{label}</span>
      </button>
      {active && (
        <span className="pointer-events-none absolute top-0 left-1/2 -translate-x-1/2">
          {sort.desc ? (
            <ChevronDown className="size-3" aria-hidden />
          ) : (
            <ChevronUp className="size-3" aria-hidden />
          )}
        </span>
      )}
      <div
        role="separator"
        aria-orientation="vertical"
        aria-label={t("welcome.resizeColumn")}
        title={t("welcome.resizeColumn")}
        onPointerDown={(event) => onStart(column, event)}
        className="absolute top-1/2 -right-1.5 h-3 w-1.5 -translate-y-1/2 cursor-col-resize rounded-full bg-border hover:bg-[#107C41]/50"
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
/** One row's selection and activation, as DetailsView wires it to the page. */
export interface FileRowInteraction {
  /** Opens the row — or, for a workbook in a multi-selection, the selection. */
  onOpen: () => void;
  /** Right-clicking a row outside the selection selects it first. */
  onContextMenu: () => void;
  /** The row is among the selected ones. */
  selected: boolean;
  onSelect: (event: ReactMouseEvent) => void;
}

export function FileRow({
  row: { path, name, dir, missing, pinned, listed },
  modified,
  size,
  gridStyle,
  interaction: { onOpen, onContextMenu, selected, onSelect },
  onToggle,
  onForget,
  onRefresh,
  density,
}: {
  row: TableRow;
  modified: string;
  size: string;
  /** The shared column widths, so the header and every row line up. */
  gridStyle: CSSProperties;
  interaction: FileRowInteraction;
  onToggle: (path: string) => void;
  onForget: (path: string) => void;
  /** Reads the folder the row sits in again; only while browsing one. */
  onRefresh?: () => void;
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
  const open = onOpen;
  const reveal = () => void revealItemInDir(path).catch(() => toast.error(t("toast.openFailed")));

  return (
    <ContextMenu>
      <ContextMenuTrigger asChild>
        <div
          data-home-row={path}
          className={cn(
            GRID,
            "group border-b border-border/60 px-3",
            spacing,
            selected ? "bg-accent/60" : "hover:bg-accent/40",
          )}
          style={gridStyle}
          onClick={onSelect}
          onDoubleClick={open}
          onContextMenu={onContextMenu}
        >
          <button
            type="button"
            onClick={(event) => {
              event.stopPropagation();
              // A keyboard activation is a click with no pointer behind it:
              // Enter opens, a single mouse click only selects, as Explorer's do.
              if (event.detail === 0) open();
              else onSelect(event);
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
