import { useEffect, useMemo, useState } from "react";

import { fileInfo, type FileInfo } from "@/lib/data/fileInfo";
import { listDirectory, type DirEntry } from "@/lib/data/fileTree";
import { fileName } from "@/lib/data/recent";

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
  /** Newest first, the same list the File menu shows. */
  recentFiles: string[];
  pinnedFiles: string[];
  /** Those of them the last attempt to open failed on, shown greyed. */
  missingFiles: string[];
}

/**
 * What the table shows: the browsed folder or the chosen history list, filtered
 * by the search and the format tab, plus the size and date readings behind it.
 */
export function useHomeEntries({
  folder,
  category,
  query,
  list,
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

  /** The list the page draws from while no folder is browsed. */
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

  const refresh = () => setRefreshKey((key) => key + 1);

  return { base, entries, rows, meta, refresh };
}
