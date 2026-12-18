import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type Dispatch,
  type RefObject,
  type SetStateAction,
} from "react";
import { getCurrentWindow } from "@tauri-apps/api/window";
import { open as openFileDialog } from "@tauri-apps/plugin-dialog";

import type { SheetViews } from "@/lib/model/sheetView";
import { closeWorkbook, openWorkbook } from "@/lib/data/excel";
import { setWorkbookTheme } from "@/lib/model/palette";
import { initialView } from "@/lib/core/viewMode";
import { savedCursor } from "@/lib/model/selection";
import type { Tab } from "@/lib/model/tabs";
import {
  fileName,
  folderKey,
  folderName,
  forgetAllFiles,
  forgetFile,
  markFileMissing,
  readMissingFiles,
  readPinnedFiles,
  readRecentFiles,
  rememberFile,
  unpinDir,
  unpinFile,
} from "@/lib/data/recent";

const EXCEL_EXTENSIONS = ["xlsx", "xlsm", "xls", "xlsb", "ods"];

export function looksLikeWorkbook(path: string): boolean {
  const lower = path.toLowerCase();
  return EXCEL_EXTENSIONS.some((ext) => lower.endsWith(`.${ext}`));
}

/** The open tabs and which one is showing, as the window's app hooks share them. */
export interface WorkbookTabs {
  active: Tab | null;
  activePath: string | null;
  setTabs: Dispatch<SetStateAction<Tab[]>>;
  updateActive: (patch: Partial<Omit<Tab, "info">>) => void;
}

export interface UseWorkbooksOptions {
  setError: Dispatch<SetStateAction<string | null>>;
  /** The per-sheet state a closed tab takes with it. */
  views: RefObject<SheetViews>;
  /**
   * Drops a tab's undo steps when it closes. A ref because the history is built
   * on this hook's own `selectTab`, so the two are wired in that order.
   */
  forgetHistoryRef: RefObject<(path: string) => void>;
}

/**
 * The workbooks the window holds open, as tabs, and the places they come from:
 * the picker, the File menu's recent list, the start page's own tab, the tab
 * strip's order, and closing or reading one again.
 */
export function useWorkbooks({ setError, views, forgetHistoryRef }: UseWorkbooksOptions) {
  const [tabs, setTabs] = useState<Tab[]>([]);
  const [activePath, setActivePath] = useState<string | null>(null);
  /** The workbook paths the File menu offers, newest first. */
  const [recentFiles, setRecentFiles] = useState<string[]>(readRecentFiles);
  /** Those of them that would not open, which the menu greys out. */
  const [missingFiles, setMissingFiles] = useState<string[]>(readMissingFiles);
  /**
   * The folder the next picker starts in: one picked in a file tree, or the
   * folder a workbook was last opened from.
   */
  const pickedFolder = useRef<string | null>(null);
  const rememberFolder = useCallback((path: string) => {
    pickedFolder.current = path;
  }, []);

  const active = useMemo(
    () => tabs.find((tab) => tab.info.path === activePath) ?? null,
    [tabs, activePath],
  );

  /**
   * The colour menus follow the workbook on screen — Excel offers the open
   * file's theme colours, so switching tabs switches the grid under them. A
   * file with no theme leaves the palette its stock one.
   */
  useEffect(() => {
    setWorkbookTheme(active?.info.themeColors ?? null);
  }, [active]);

  /**
   * The window is titled after the workbook showing — Excel's own title is the
   * same shape — so several windows are told apart on the taskbar. The start
   * page, having no file, is the app's name alone.
   */
  const activeName = active ? fileName(active.info.path) : null;
  useEffect(() => {
    void getCurrentWindow()
      .setTitle(activeName ? `${activeName} - SheetLens` : "SheetLens")
      .catch(() => {});
  }, [activeName]);

  const activeSheet = useMemo(() => {
    if (!active) return null;
    return active.info.sheets.find((sheet) => sheet.name === active.sheet) ?? null;
  }, [active]);

  const openPaths = useCallback(
    async (paths: string[]) => {
      setError(null);
      for (const path of paths) {
        try {
          const info = await openWorkbook(path);
          // Excel opens on the tab the file was saved with, not on the first
          // one; a hidden sheet cannot be current, so it is skipped.
          const opening =
            info.sheets.find((sheet) => sheet.selected && !sheet.hidden) ??
            info.sheets.find((sheet) => !sheet.hidden) ??
            info.sheets[0];
          const cursor = savedCursor(opening?.selection);
          setTabs((prev) =>
            prev.some((tab) => tab.info.path === info.path)
              ? prev
              : [
                  ...prev,
                  {
                    info,
                    // A workbook opens on the sheet it was saved on. One it
                    // hides has no tab to be current, which is the sheet Excel
                    // would be on too.
                    sheet: opening?.name ?? "",
                    cursors: cursor && opening ? { [opening.name]: cursor } : {},
                    marks: new Map(),
                    formats: new Map(),
                    textColors: new Map(),
                    frozen: {},
                    filterPane: {},
                    sessionOutline: {},
                    splitAt: {},
                    tabColors: new Map(),
                    sheetHidden: new Map(),
                    defaultView: initialView(info, opening),
                    views: {},
                    revision: 0,
                  },
                ],
          );
          setActivePath(info.path);
          // Where this workbook lives is where the next picker starts: a file
          // opened from the tree is the strongest hint of the folder wanted.
          const cut = Math.max(info.path.lastIndexOf("/"), info.path.lastIndexOf("\\"));
          if (cut > 0) pickedFolder.current = info.path.slice(0, cut);
          setRecentFiles(rememberFile(info.path));
          setMissingFiles(readMissingFiles());
        } catch (reason: unknown) {
          setError(`${path} — ${String(reason)}`);
          // A drag can fail on a file that is not in the menu; marking it is
          // harmless, since only the ones that are get greyed.
          setMissingFiles(markFileMissing(path));
        }
      }
    },
    [setError],
  );

  /** The picker's own flow, with an optional folder to start it in. */
  const pickWorkbooks = useCallback(
    async (defaultPath?: string) => {
      try {
        const start = defaultPath ?? pickedFolder.current;
        const picked = await openFileDialog({
          ...(start ? { defaultPath: start } : {}),
          multiple: true,
          filters: [{ name: "Excel", extensions: EXCEL_EXTENSIONS }],
        });
        if (!picked) return;
        await openPaths(Array.isArray(picked) ? picked : [picked]);
      } catch (reason: unknown) {
        setError(String(reason));
      }
    },
    [openPaths, setError],
  );

  const handleOpen = useCallback(() => {
    void pickWorkbooks();
  }, [pickWorkbooks]);

  /**
   * A folder off the start page's own column: the same picker, already inside
   * it. The folder button is not a second way to open a workbook — it is the
   * same way, starting one step in.
   */
  const handleOpenInDirectory = useCallback(
    (directory: string) => {
      void pickWorkbooks(directory);
    },
    [pickWorkbooks],
  );

  /** A path off the File menu's list, which opens exactly as the picker would. */
  const handleOpenRecent = useCallback(
    (path: string) => {
      void openPaths([path]);
    },
    [openPaths],
  );

  /** Takes one entry out of the File menu's list. Any tab it opened stays. */
  const handleForgetRecent = useCallback((path: string) => {
    setRecentFiles(forgetFile(path));
    setMissingFiles(readMissingFiles());
  }, []);

  const handleClearRecents = useCallback(() => {
    forgetAllFiles();
    setRecentFiles([]);
    setMissingFiles([]);
  }, []);

  /**
   * Takes a folder off the start page with everything it held: its pin, and
   * every workbook in it out of both file lists. The page lists a folder
   * because its workbooks come from there, so dropping the folder alone would
   * bring it back with the next workbook looked at.
   */
  const handleForgetFolder = useCallback((folder: string) => {
    const key = folderKey(folder);
    const inside = (path: string) => folderKey(folderName(path)) === key;
    for (const path of readRecentFiles()) if (inside(path)) forgetFile(path);
    for (const path of readPinnedFiles()) if (inside(path)) unpinFile(path);
    unpinDir(folder);
    setRecentFiles(readRecentFiles());
    setMissingFiles(readMissingFiles());
  }, []);

  /**
   * The "+" beside the file tabs. It opens the start page as a tab of its own —
   * and, pressed while the start page is already showing, opens the picker,
   * because that is what the start page is for.
   */
  /**
   * The strip's "+": a new tab, which is the start page — or the picker when
   * that page is already the one showing.
   */
  const handleNewTab = useCallback(() => {
    if (activePath === null) {
      void handleOpen();
      return;
    }
    setActivePath(null);
  }, [activePath, handleOpen]);

  /** The tab a click picked is the one showing. */
  const selectTab = useCallback((path: string) => {
    setActivePath(path);
  }, []);

  /**
   * A tab dragged along the strip. It moves in this list and nowhere else —
   * the order is the reader's, not the workbook's — and the tab showing stays
   * the tab showing, since the cursors travel with their own entry.
   */
  const handleReorderTabs = useCallback((from: number, to: number) => {
    setTabs((prev) => {
      if (from === to) return prev;
      if (from < 0 || from >= prev.length || to < 0 || to >= prev.length) return prev;
      const next = [...prev];
      const [moved] = next.splice(from, 1);
      next.splice(to, 0, moved);
      return next;
    });
  }, []);

  const updateActive = useCallback(
    (patch: Partial<Omit<Tab, "info">>) => {
      setTabs((prev) =>
        prev.map((tab) => (tab.info.path === activePath ? { ...tab, ...patch } : tab)),
      );
    },
    [activePath],
  );

  const closeTab = useCallback(
    (path: string) => {
      void closeWorkbook(path).catch(() => {});
      views.current?.delete(path);
      forgetHistoryRef.current(path);
      const remaining = tabs.filter((tab) => tab.info.path !== path);
      setTabs(remaining);
      if (activePath === path) setActivePath(remaining.at(-1)?.info.path ?? null);
    },
    [tabs, activePath, views, forgetHistoryRef],
  );

  /**
   * Closes several tabs at once: the strip's menu takes away the others, the
   * ones on one side of it, or all of them. `activate` is the tab the menu was
   * opened on — it survives the sweep and is the one left showing, the way a
   * browser leaves the tab you cleared the rest out from.
   */
  const closeTabs = useCallback(
    (paths: string[], activate?: string) => {
      if (paths.length === 0) return;
      const gone = new Set(paths);
      for (const path of paths) {
        void closeWorkbook(path).catch(() => {});
        views.current?.delete(path);
        forgetHistoryRef.current(path);
      }
      const remaining = tabs.filter((tab) => !gone.has(tab.info.path));
      setTabs(remaining);
      if (activate !== undefined && !gone.has(activate)) setActivePath(activate);
      else if (activePath !== null && gone.has(activePath)) {
        setActivePath(remaining.at(-1)?.info.path ?? null);
      }
    },
    [tabs, activePath, views, forgetHistoryRef],
  );

  /**
   * Reads a workbook again from disk, for the file that changed underneath us —
   * Excel had it open, or something else wrote it.
   *
   * Reading it again starts the tab over: everything the session laid over the
   * workbook — sheet sizes, hidden lines, shapes, filters, marks, colours, the
   * current sheet and cursor — comes from the file as it now stands, as if the
   * tab had been closed and opened again in the same place.
   */
  const reloadTab = useCallback(
    async (path: string) => {
      try {
        const info = await openWorkbook(path);
        views.current?.delete(path);
        forgetHistoryRef.current(path);
        setTabs((prev) =>
          prev.map((tab) => {
            if (tab.info.path !== path) return tab;
            // Excel opens on the tab the file was saved with, not on the first
            // one; a hidden sheet cannot be current, so it is skipped.
            const opening =
              info.sheets.find((sheet) => sheet.selected && !sheet.hidden) ??
              info.sheets.find((sheet) => !sheet.hidden) ??
              info.sheets[0];
            const cursor = savedCursor(opening?.selection);
            return {
              info,
              sheet: opening?.name ?? "",
              cursors: cursor && opening ? { [opening.name]: cursor } : {},
              marks: new Map(),
              formats: new Map(),
              textColors: new Map(),
              frozen: {},
              filterPane: {},
              sessionOutline: {},
              splitAt: {},
              tabColors: new Map(),
              sheetHidden: new Map(),
              defaultView: initialView(info, opening),
              views: {},
              revision: tab.revision + 1,
            };
          }),
        );
        setError(null);
      } catch (reason: unknown) {
        setError(`${path} — ${String(reason)}`);
      }
    },
    [setError, views, forgetHistoryRef],
  );

  /**
   * File ▸ Close, which is the tab's × for whichever workbook is showing. It is
   * nothing at all while the start page is, which is why the entry is offered
   * disabled rather than left to do something surprising.
   */
  const handleCloseWorkbook = useCallback(() => {
    if (activePath !== null) closeTab(activePath);
  }, [activePath, closeTab]);

  return {
    tabs,
    setTabs,
    activePath,
    setActivePath,
    active,
    activeSheet,
    recentFiles,
    missingFiles,
    openPaths,
    handleOpen,
    handleOpenInDirectory,
    handleOpenRecent,
    handleForgetRecent,
    handleClearRecents,
    handleForgetFolder,
    handleNewTab,
    rememberFolder,
    selectTab,
    handleReorderTabs,
    updateActive,
    closeTab,
    closeTabs,
    reloadTab,
    handleCloseWorkbook,
  };
}
