import {
  type CSSProperties,
  type MouseEvent as ReactMouseEvent,
  useMemo,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { useTranslation } from "react-i18next";

import {
  dateLabel,
  FileGlyph,
  FileRow,
  GRID,
  HeaderCell,
  sizeLabel,
} from "@/components/app/WelcomeFileRow";
import type { TableRow } from "@/hooks/app/useHomeEntries";
import type { FileInfo } from "@/lib/data/fileInfo";
import type { HomeColumns } from "@/lib/ui/homeColumns";
import type { HomeSort, HomeSortKey } from "@/lib/ui/homeSort";
import { cn } from "@/lib/ui/utils";

/** The details table: its column heads, then one row per file or folder. */
export function DetailsView({
  rows,
  meta,
  gridStyle,
  startColumnDrag,
  sort,
  onSort,
  density,
  selected,
  onSelect,
  onOpen,
  onContextMenu,
  onToggle,
  onForget,
  onRefresh,
}: {
  rows: TableRow[];
  meta: Record<string, FileInfo>;
  gridStyle: CSSProperties;
  startColumnDrag: (column: keyof HomeColumns, event: ReactPointerEvent<HTMLDivElement>) => void;
  sort: HomeSort;
  onSort: (column: HomeSortKey) => void;
  density: "small" | "medium" | "large";
  selected: ReadonlySet<string>;
  onSelect: (row: TableRow, event: ReactMouseEvent) => void;
  onOpen: (row: TableRow) => void;
  onContextMenu: (row: TableRow) => void;
  onToggle: (path: string) => void;
  onForget: (path: string) => void;
  onRefresh?: () => void;
}) {
  const { t, i18n } = useTranslation();
  const dateFormat = useMemo(
    () =>
      new Intl.DateTimeFormat(i18n.language, { year: "numeric", month: "short", day: "numeric" }),
    [i18n.language],
  );

  return (
    <>
      <div
        className={cn(
          GRID,
          "sticky top-0 z-10 border-b border-border bg-background px-3 py-1.5 text-xs tracking-wide text-muted-foreground uppercase",
        )}
        style={gridStyle}
      >
        <HeaderCell
          label={t("welcome.name")}
          column="name"
          sort={sort}
          onSort={onSort}
          onStart={startColumnDrag}
        />
        <HeaderCell
          label={t("welcome.location")}
          column="location"
          sort={sort}
          onSort={onSort}
          onStart={startColumnDrag}
        />
        <HeaderCell
          label={t("welcome.modified")}
          column="modified"
          sort={sort}
          onSort={onSort}
          onStart={startColumnDrag}
        />
        <HeaderCell
          label={t("welcome.size")}
          column="size"
          sort={sort}
          onSort={onSort}
          onStart={startColumnDrag}
        />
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
          onOpen={() => onOpen(row)}
          onContextMenu={() => onContextMenu(row)}
          onToggle={onToggle}
          onForget={onForget}
          onRefresh={onRefresh}
          selected={selected.has(row.path)}
          onSelect={(event) => onSelect(row, event)}
          density={density}
        />
      ))}
    </>
  );
}

/** A row of the compact list view: the glyph and the name, in columns. */
function FileListEntry({
  row,
  density,
  selected,
  onSelect,
  onOpen,
  onContextMenu,
}: {
  row: TableRow;
  density: "small" | "medium" | "large";
  selected: boolean;
  onSelect: (event: ReactMouseEvent) => void;
  onOpen: () => void;
  onContextMenu: () => void;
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
      data-home-row={row.path}
      title={row.path}
      onClick={onSelect}
      onDoubleClick={onOpen}
      onContextMenu={onContextMenu}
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
  onContextMenu,
}: {
  row: TableRow;
  iconSize: number;
  selected: boolean;
  onSelect: (event: ReactMouseEvent) => void;
  onOpen: () => void;
  onContextMenu: () => void;
}) {
  return (
    <div
      role="option"
      aria-selected={selected}
      data-home-row={row.path}
      title={row.path}
      onClick={onSelect}
      onDoubleClick={onOpen}
      onContextMenu={onContextMenu}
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

/** The compact list view: name and glyph in a wrapping column flow. */
export function ListView({
  rows,
  density,
  selected,
  onSelect,
  onOpen,
  onContextMenu,
}: {
  rows: TableRow[];
  density: "small" | "medium" | "large";
  selected: ReadonlySet<string>;
  onSelect: (row: TableRow, event: ReactMouseEvent) => void;
  onOpen: (row: TableRow) => void;
  onContextMenu: (row: TableRow) => void;
}) {
  return (
    <div className="grid grid-cols-[repeat(auto-fill,minmax(200px,1fr))] gap-x-3 gap-y-0.5 pb-3">
      {rows.map((row) => (
        <FileListEntry
          key={row.path}
          row={row}
          density={density}
          selected={selected.has(row.path)}
          onSelect={(event) => onSelect(row, event)}
          onOpen={() => onOpen(row)}
          onContextMenu={() => onContextMenu(row)}
        />
      ))}
    </div>
  );
}

/** The icon views: large glyphs over the names, sized by the Ctrl+wheel. */
export function TilesView({
  rows,
  iconSize,
  selected,
  onSelect,
  onOpen,
  onContextMenu,
}: {
  rows: TableRow[];
  iconSize: number;
  selected: ReadonlySet<string>;
  onSelect: (row: TableRow, event: ReactMouseEvent) => void;
  onOpen: (row: TableRow) => void;
  onContextMenu: (row: TableRow) => void;
}) {
  return (
    <div
      className="grid gap-1 pb-3"
      style={{ gridTemplateColumns: `repeat(auto-fill, minmax(${iconSize + 64}px, 1fr))` }}
    >
      {rows.map((row) => (
        <FileTile
          key={row.path}
          row={row}
          iconSize={iconSize}
          selected={selected.has(row.path)}
          onSelect={(event) => onSelect(row, event)}
          onOpen={() => onOpen(row)}
          onContextMenu={() => onContextMenu(row)}
        />
      ))}
    </div>
  );
}
