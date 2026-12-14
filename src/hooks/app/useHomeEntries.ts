import { useEffect, useMemo, useState } from "react";

import { fileInfo, type FileInfo } from "@/lib/data/fileInfo";
import { listDirectory, searchDirectory, type DirEntry } from "@/lib/data/fileTree";
import { fileName, folderName } from "@/lib/data/recent";
import type { HomeSort } from "@/lib/ui/homeSort";

/** The extensions the app opens, so "Spreadsheets" can tell them from anything else. */
const WORKBOOK_EXTENSIONS = ["xlsx", "xlsm", "xls", "xlsb", "ods"];

function isWorkbook(path: string): boolean {
  const lower = path.toLowerCase();
  return WORKBOOK_EXTENSIONS.some((ext) => lower.endsWith(`.${ext}`));
}

/** One line of the table, whether it came from a folder or from the history. */
export interface TableRow {
  path: string;
  name: string;
  dir: boolean;
  missing: boolean;
  pinned: boolean;
  /** A recent or pinned entry, which can be taken off the page; a folder's cannot. */
  listed: boolean;
}

interface HomeEntriesOptions {
  /** The folder the table is showing; null for the recent and pinned lists. */
  folder: string | null;
  /** The tab above the table: everything, or only the workbooks. */
  category: "all" | "sheet";
  query: string;
  /** Which of the sidebar's two lists the table shows. */
  list: "recent" | "pinned";
  /** The column whose head was clicked, and which way it points; the name by default. */
  sort: HomeSort;
  /** Newest first, the same list the File menu shows. */
  recentFiles: string[];
  pinnedFiles: string[];
  /** Those of them the last attempt to open failed on, shown greyed. */
  missingFiles: string[];
}

/**
 * The table in the order its head was clicked for: folders above the workbooks
 * whatever the column says, the chosen column inside each group, and the name
 * breaking ties. A row the column has no reading for (a folder's size, a file
 * that has moved) stays at the foot either way the arrow points.
 */
function compareRows(
  a: TableRow,
  b: TableRow,
  meta: Record<string, FileInfo>,
  sort: HomeSort,
): number {
  const name = (x: TableRow, y: TableRow) =>
    x.name.localeCompare(y.name, undefined, { sensitivity: "base" });
  if (a.dir !== b.dir) return a.dir ? -1 : 1;
  if (sort.key === "name") {
    const order = name(a, b);
    return sort.desc ? -order : order;
  }
  if (sort.key === "location") {
    const order = folderName(a.path).localeCompare(folderName(b.path), undefined, {
      sensitivity: "base",
    });
    if (order !== 0) return sort.desc ? -order : order;
  } else {
    const field = sort.key === "modified" ? "modified" : "size";
    const av = meta[a.path]?.[field] ?? null;
    const bv = meta[b.path]?.[field] ?? null;
    if (av === null || bv === null) {
      if (av !== bv) return av === null ? 1 : -1;
    } else if (av !== bv) {
      return sort.desc ? bv - av : av - bv;
    }
  }
  return name(a, b);
}

/**
 * What the table shows: the browsed folder — searched by walking below it —
 * or the chosen history list, filtered by the search and the format tab,
 * sorted by the clicked head, plus the size and date readings behind it.
 */
export function useHomeEntries({
  folder,
  category,
  query,
  list,
  sort,
  recentFiles,
  pinnedFiles,
  missingFiles,
}: HomeEntriesOptions) {
  const missing = useMemo(() => new Set(missingFiles), [missingFiles]);
  const pinned = useMemo(() => new Set(pinnedFiles), [pinnedFiles]);
  /** What that folder holds — its folders and workbooks — newest read wins. */
  const [entries, setEntries] = useState<DirEntry[]>([]);
  /** Bumped to read the folder again, which the row menu's Refresh does. */
  const [refreshKey, setRefreshKey] = useState(0);
  /** Size and modification time, by path; a missing file simply has none. */
  const [meta, setMeta] = useState<Record<string, FileInfo>>({});
  /**
   * What the search last found below the folder, and the folder and query it
   * was found for: a newer query keeps the older rows up until its own answer
   * is back, and a folder the page has left is not owed those rows at all.
   */
  const [found, setFound] = useState<{
    folder: string;
    query: string;
    entries: DirEntry[];
  } | null>(null);

  const paths = useMemo(
    () => [
      ...new Set([
        ...recentFiles,
        ...pinnedFiles,
        ...entries.map((entry) => entry.path),
        ...(found !== null && found.folder === folder
          ? found.entries.map((entry) => entry.path)
          : []),
      ]),
    ],
    [recentFiles, pinnedFiles, entries, found, folder],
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

  /**
   * The search walks the folder rather than filtering the one level the table
   * lists, so a workbook in a subfolder is found too. Typing waits 200 ms, as
   * the tree's search does, and an older query's answer is thrown away rather
   * than laid over a newer one.
   */
  useEffect(() => {
    if (!folder) return;
    const text = query.trim();
    if (!text) return;
    let cancelled = false;
    const timer = window.setTimeout(() => {
      searchDirectory(folder, text)
        .then((rows) => {
          if (!cancelled) setFound({ folder, query: text, entries: rows });
        })
        .catch(() => {
          if (!cancelled) setFound({ folder, query: text, entries: [] });
        });
    }, 200);
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [folder, query, refreshKey]);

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

  /** The list the page draws from while no folder is browsed. */
  const base = list === "pinned" ? pinnedFiles : recentFiles;
  const text = query.trim();
  const needle = text.toLowerCase();
  /**
   * The folder's rows: the walk's own results once they are back for this
   * query, and until then whatever the level the table already listed matches
   * by name, so a keystroke is answered at once.
   */
  const level = needle
    ? entries.filter((entry) => entry.name.toLowerCase().includes(needle))
    : entries;
  const shown =
    found !== null && found.folder === folder && found.query === text ? found.entries : level;
  const rows: TableRow[] = folder
    ? shown
        .filter((entry) => category === "all" || !entry.dir)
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
  rows.sort((a, b) => compareRows(a, b, meta, sort));
  const refresh = () => setRefreshKey((key) => key + 1);

  return { base, entries, rows, meta, refresh };
}
