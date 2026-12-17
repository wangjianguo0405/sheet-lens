import { useCallback, useEffect, useRef, useState } from "react";
import { useTranslation } from "react-i18next";
import { open as openFolderDialog } from "@tauri-apps/plugin-dialog";
import { toast } from "sonner";
import {
  EllipsisVertical,
  FoldVertical,
  Loader2,
  LocateFixed,
  Plus,
  RotateCw,
  Search,
  UnfoldVertical,
  X,
} from "lucide-react";

import { Hint } from "@/components/shared/Hint";
import {
  DropdownMenu,
  DropdownMenuCheckboxItem,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Input } from "@/components/ui/input";
import { copyText } from "@/lib/ui/clipboard";
import {
  listDirectory,
  readTreeAutoLocate,
  readTreeNames,
  readTreeOpen,
  readTreeRoots,
  relativeUnderRoots,
  searchTree,
  storeTreeAutoLocate,
  storeTreeNames,
  storeTreeOpen,
  storeTreeRoots,
  type FoundFile,
} from "@/lib/data/fileTree";
import { folderKey } from "@/lib/data/recent";
import { cn } from "@/lib/ui/utils";
import {
  HEAD,
  HEAD_ACTION,
  SWEEP_BATCH,
  SWEEP_COMMIT,
  foldersTo,
  pruneToTree,
  searchKeys,
  underFolder,
  type FoldActions,
  type Node,
  type ReadResult,
  type SearchNode,
} from "@/components/sidebar/FileTreeModel";
import {
  copyMenu,
  folderMenu,
  foldItems,
  workbookMenu,
  type TreeMenuActions,
} from "@/components/sidebar/FileTreeMenus";
import { folderRow, searchRootRow, type TreeRowsProps } from "@/components/sidebar/FileTreeRows";

interface FileTreeProps {
  /** The workbook on screen, marked when the tree reaches it. */
  currentPath: string | null;
  onOpenFile: (path: string) => void;
  /** Called when a folder row is clicked, alongside expanding it. */
  onSelectFolder?: (path: string) => void;
  /** The folder the page below is showing, highlighted as selected. */
  selectedPath?: string | null;
  /** Whether a click on a folder also folds it open — the workbook tree's habit. */
  clickExpands?: boolean;
  /** Draw folders only; the page beside it lists the files. */
  hideFiles?: boolean;
  /**
   * Told each folder that was just read again — the header's refresh or a
   * row's — so a page beside the tree showing that folder can read it again
   * too.
   */
  onRefreshed?: (path: string) => void;
}

/**
 * The reader's folder tree: roots they add by hand, opened one level at a
 * time.
 *
 * It runs on the real filesystem, through the app's own `list_directory` — a
 * folder is read when it is opened and not before, so a root as wide as a
 * checkout costs nothing until it is walked. Clicking a workbook opens it the
 * same way the File menu's history does.
 *
 * The rows and their menus live in `FileTreeRows` and `FileTreeMenus`; this
 * file owns the state they draw from — the readings, the open folders, the
 * search and the rename box.
 */
export function FileTree({
  currentPath,
  onOpenFile,
  onSelectFolder,
  selectedPath = null,
  clickExpands = false,
  hideFiles = false,
  onRefreshed,
}: FileTreeProps) {
  const { t } = useTranslation();
  const [roots, setRoots] = useState<string[]>(readTreeRoots);
  const [open, setOpen] = useState<Set<string>>(() => new Set(readTreeOpen()));
  const [nodes, setNodes] = useState<Map<string, Node>>(new Map());
  /**
   * The reads on their way, by path. A second ask — the same row clicked
   * twice, or a sweep reaching a folder that is already opening — waits on the
   * first and gets the same answer rather than asking the disk again.
   */
  const inflight = useRef(new Map<string, Promise<ReadResult>>());
  /** `open` as the latest render left it, for the asynchronous sweeps below. */
  const openRef = useRef(open);
  openRef.current = open;
  /** `nodes` likewise, so a sweep can reuse a listing it already has. */
  const nodesRef = useRef(nodes);
  nodesRef.current = nodes;
  const [query, setQuery] = useState("");
  const [searching, setSearching] = useState(false);
  const [results, setResults] = useState<FoundFile[]>([]);
  const [busy, setBusy] = useState(false);
  /** Bumped by the filtered view's refresh: the same query, asked again. */
  const [searchTick, setSearchTick] = useState(0);
  /** The query the results on screen answer, so a refresh can keep the folds. */
  const searched = useRef("");
  /** The result folders folded away; every one is open until pointed at. */
  const [folded, setFolded] = useState<Set<string>>(new Set());
  /** The names the roots are shown under, given by hand and keyed by folderKey. */
  const [names, setNames] = useState<Record<string, string>>(readTreeNames);
  /** The root whose name is being typed, and what the box holds meanwhile. */
  const [renaming, setRenaming] = useState<string | null>(null);
  const [draft, setDraft] = useState("");
  /** Escape ends the edit without saving, though the box then also loses focus. */
  const cancelled = useRef(false);
  const [autoLocate, setAutoLocate] = useState(readTreeAutoLocate);
  /** The list's scroller, so a located row can be brought into the fold. */
  const listRef = useRef<HTMLDivElement | null>(null);
  /** The folders whose listing has arrived, so a locate reads only the new ones. */
  const ready = useRef(new Set<string>());
  /** The workbook still to be brought into sight, once its rows exist. */
  const [reveal, setReveal] = useState<string | null>(null);
  /** Read through a ref so `load` keeps its identity while a refresh is announced. */
  const onRefreshedRef = useRef(onRefreshed);
  onRefreshedRef.current = onRefreshed;

  const load = useCallback((path: string, keep = false): Promise<ReadResult> => {
    const running = inflight.current.get(path);
    if (running) return running;
    if (keep) onRefreshedRef.current?.(path);
    setNodes((prev) => {
      // A refresh leaves the listing it is replacing on screen until the new
      // one arrives: folding the rows away for a frame takes the reader's
      // scroll position with them.
      if (keep && prev.get(path)?.state === "ready") return prev;
      return new Map(prev).set(path, { state: "loading" });
    });
    const read = listDirectory(path)
      .then((entries): ReadResult => {
        ready.current.add(folderKey(path));
        setNodes((prev) => new Map(prev).set(path, { state: "ready", entries }));
        return { entries };
      })
      .catch((reason: unknown): ReadResult => {
        ready.current.delete(folderKey(path));
        setNodes((prev) => new Map(prev).set(path, { state: "error", message: String(reason) }));
        return { error: String(reason) };
      })
      .finally(() => {
        inflight.current.delete(path);
      });
    inflight.current.set(path, read);
    return read;
  }, []);

  /**
   * Reads a folder for a sweep, committing nothing of its own: a sweep lands a
   * whole level's listings in one update, where a render per folder made a
   * large expand re-render the tree once per read and crawl.
   *
   * A listing the tree already holds is reused — expanding is not refreshing.
   */
  const readQuiet = useCallback((path: string): Promise<ReadResult> => {
    const running = inflight.current.get(path);
    if (running) return running;
    const held = nodesRef.current.get(path);
    if (held?.state === "ready") return Promise.resolve({ entries: held.entries });
    const read = listDirectory(path)
      .then((entries): ReadResult => {
        ready.current.add(folderKey(path));
        return { entries };
      })
      .catch((reason: unknown): ReadResult => {
        ready.current.delete(folderKey(path));
        return { error: String(reason) };
      })
      .finally(() => {
        inflight.current.delete(path);
      });
    inflight.current.set(path, read);
    return read;
  }, []);

  /** Reads a list of folders, a batch at a time, answering in the order given. */
  const readMany = useCallback(
    async (folders: string[]): Promise<ReadResult[]> => {
      const results: ReadResult[] = [];
      for (let at = 0; at < folders.length; at += SWEEP_BATCH) {
        const batch = folders.slice(at, at + SWEEP_BATCH);
        results.push(...(await Promise.all(batch.map((folder) => readQuiet(folder)))));
      }
      return results;
    },
    [readQuiet],
  );

  /**
   * The folders left open last time come back open, and their contents have to
   * be asked for again: only the opening is remembered, not the listing. They
   * are read and landed a batch at a time, for the same reason a sweep is: a
   * tree left with thousands of folders open comes back without a render per
   * folder.
   */
  useEffect(() => {
    const stored = readTreeOpen();
    let cancelled = false;
    void (async () => {
      for (let at = 0; at < stored.length; at += SWEEP_COMMIT) {
        const batch = stored.slice(at, at + SWEEP_COMMIT);
        const results = await readMany(batch);
        if (cancelled) return;
        setNodes((prev) => {
          const next = new Map(prev);
          batch.forEach((folder, index) => {
            const result = results[index];
            next.set(
              folder,
              "entries" in result
                ? { state: "ready", entries: result.entries }
                : { state: "error", message: result.error },
            );
          });
          return next;
        });
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [readMany]);

  // The tree lists only what has been opened, so a workbook the reader has not
  // walked down to is found by sweeping the roots instead — a level at a time
  // would never reach it. Typing waits 200 ms; a slower answer than that is
  // thrown away rather than laid over a newer one.
  useEffect(() => {
    const text = query.trim();
    if (!text) {
      searched.current = "";
      setResults([]);
      setBusy(false);
      return;
    }
    let cancelled = false;
    setBusy(true);
    // A new query finds its own branches; a folder folded for the old one would
    // hide matches the reader has not seen yet. Asking the same one again keeps
    // them: a refresh is not a new search.
    if (searched.current !== text) {
      searched.current = text;
      setFolded(new Set());
    }

    const timer = window.setTimeout(() => {
      searchTree(roots, text)
        .then((found) => {
          if (!cancelled) setResults(found);
        })
        .catch(() => {
          if (!cancelled) setResults([]);
        })
        .finally(() => {
          if (!cancelled) setBusy(false);
        });
    }, 200);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [roots, query, searchTick]);

  /**
   * Brings the workbook on screen back into the tree: every folder above it is
   * opened and read, however deep, and the row itself is left to the effect
   * below. A workbook under none of the roots is not in the tree at all, and
   * is left alone.
   *
   * The folders are opened whatever the search box says; only the scroll waits
   * for the tree's own rows.
   */
  const locate = useCallback(() => {
    if (currentPath === null) return;
    const chain = roots.map((root) => foldersTo(root, currentPath)).find((path) => path.length > 0);
    if (!chain) {
      setReveal(null);
      return;
    }
    setOpen((prev) => {
      const known = new Set([...prev].map(folderKey));
      const next = new Set(prev);
      for (const folder of chain) {
        if (!known.has(folderKey(folder))) next.add(folder);
      }
      if (next.size === prev.size) return prev;
      storeTreeOpen([...next]);
      return next;
    });
    for (const folder of chain) {
      if (!ready.current.has(folderKey(folder))) void load(folder);
    }
    setReveal(currentPath);
  }, [currentPath, roots, load]);

  // Opening a workbook shows where it sits only when the reader has asked for
  // it; the header's locate button is the way to ask once, the menu always.
  useEffect(() => {
    if (autoLocate) locate();
  }, [autoLocate, locate]);

  /**
   * The folder the page has selected is brought into view the same way: its
   * ancestors are opened and read and the row is scrolled into the fold, so a
   * folder entered from the table is not selected somewhere off screen.
   */
  useEffect(() => {
    if (selectedPath === null) return;
    const chain = roots
      .map((root) => foldersTo(root, selectedPath))
      .find((path) => path.length > 0);
    if (!chain) return;
    setOpen((prev) => {
      const known = new Set([...prev].map(folderKey));
      const next = new Set(prev);
      for (const folder of chain) {
        if (!known.has(folderKey(folder))) next.add(folder);
      }
      if (next.size === prev.size) return prev;
      storeTreeOpen([...next]);
      return next;
    });
    for (const folder of chain) {
      if (!ready.current.has(folderKey(folder))) void load(folder);
    }
    setReveal(selectedPath);
  }, [selectedPath, roots, load]);

  /** Whether the header's locate has anywhere to point: the workbook is in a root. */
  const canLocate =
    currentPath !== null && roots.some((root) => foldersTo(root, currentPath).length > 0);

  /**
   * The located row is scrolled into the fold once it exists: the folders
   * above it are still being read when the workbook opens, so it takes a
   * render or two. `nearest` leaves the list where it is when the row is
   * already in sight, as it is when the workbook was clicked in the tree.
   */
  useEffect(() => {
    if (reveal === null) return;
    // The search results carry the same marker, and the tree is not on screen.
    if (query.trim() !== "") return;
    const row = listRef.current?.querySelector<HTMLElement>("[data-current]");
    if (!row) return;
    row.scrollIntoView({ block: "nearest", inline: "nearest" });
    setReveal(null);
  }, [reveal, query, open, nodes]);

  const toggle = (path: string) => {
    const next = new Set(open);
    if (next.has(path)) next.delete(path);
    else {
      next.add(path);
      const node = nodes.get(path);
      if (!node || node.state === "error") void load(path);
    }
    setOpen(next);
    storeTreeOpen([...next]);
  };

  /** Folds or unfolds one folder of the results; the real tree is left alone. */
  const toggleFold = (key: string) =>
    setFolded((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });

  /**
   * The folding a folder of the results offers. There is nothing more to read
   * — the matches are already in hand — so a sweep is over the keys the search
   * tree drew, not over the disk.
   */
  const searchFold = (key: string, node: SearchNode, expanded: boolean): FoldActions => {
    const keys = searchKeys(key, node);
    return {
      expanded,
      toggle: () => toggleFold(key),
      expand: () =>
        setFolded((prev) => {
          const next = new Set(prev);
          for (const one of keys) next.delete(one);
          return next;
        }),
      // The row the menu was opened on stays open; it is the folders below it
      // that fold away, as they do in the tree itself.
      collapse: () =>
        setFolded((prev) => {
          const next = new Set(prev);
          for (const one of keys) if (one !== key) next.add(one);
          return next;
        }),
    };
  };

  const startRename = (path: string) => {
    cancelled.current = false;
    setDraft(names[folderKey(path)] ?? "");
    setRenaming(path);
  };

  /** Saves the box's contents; an empty box takes the name away again. */
  const commitRename = (path: string) => {
    const key = folderKey(path);
    const name = draft.trim();
    const next = { ...names };
    if (name) next[key] = name;
    else delete next[key];
    setNames(storeTreeNames(next));
    setRenaming(null);
  };

  const cancelRename = () => {
    cancelled.current = true;
    setRenaming(null);
  };

  /** Reads every open folder again — what an SVN update changed — in place. */
  const refresh = () => {
    for (const path of open) void load(path, true);
  };

  /**
   * Reads one folder and every open folder under it again, without the tree
   * folding away. This is the row's own refresh: the folder the reader is
   * looking at is the one a file was just added to, and the header's refresh
   * cannot know which row they were scrolled to.
   */
  const refreshFolder = (path: string) => {
    const key = folderKey(path);
    for (const other of open) {
      const otherKey = folderKey(other);
      if (otherKey === key || underFolder(key, otherKey)) void load(other, true);
    }
    void load(path, true);
  };

  /**
   * The filtered view's own refresh: the same query, swept again. The rows it
   * lists come from the search rather than from a folder's listing, so reading
   * one again would move nothing — what a workbook added since needs is another
   * sweep.
   */
  const refreshSearch = () => setSearchTick((tick) => tick + 1);

  /** Stores what is open, with the folders a sweep has just opened folded in. */
  const persistOpen = useCallback((added: Iterable<string>) => {
    const merged = new Set(openRef.current);
    for (const folder of added) merged.add(folder);
    storeTreeOpen([...merged]);
  }, []);

  /**
   * Opens `path` and every folder under it, reading each listing on the way
   * down.
   *
   * Each level is read a batch of folders at a time and lands in one update.
   * Committing a folder at a time re-rendered the whole tree once per listing,
   * which is what made expanding a large folder crawl: the work grew with the
   * square of the tree.
   *
   * Folder keys are what the walk has seen: a junction pointing back at a
   * folder already walked would otherwise keep it going forever.
   */
  const expandUnder = useCallback(
    async (path: string) => {
      const seen = new Set([folderKey(path)]);
      const added = new Set<string>([path]);
      // The row the menu was opened on opens first, so its children have
      // somewhere to arrive; a folder with nothing under it still opens.
      setOpen((prev) => {
        if (prev.has(path)) return prev;
        const merged = new Set(prev);
        merged.add(path);
        return merged;
      });
      let level = [path];
      while (level.length > 0) {
        const results = await readMany(level);
        const answered = new Map<string, ReadResult>();
        level.forEach((folder, index) => answered.set(folder, results[index]));
        setNodes((prev) => {
          const next = new Map(prev);
          for (const [folder, result] of answered) {
            next.set(
              folder,
              "entries" in result
                ? { state: "ready", entries: result.entries }
                : { state: "error", message: result.error },
            );
          }
          return next;
        });
        const next: string[] = [];
        for (const result of answered.values()) {
          if (!("entries" in result)) continue;
          for (const entry of result.entries) {
            if (!entry.dir) continue;
            const key = folderKey(entry.path);
            if (seen.has(key)) continue;
            seen.add(key);
            added.add(entry.path);
            next.push(entry.path);
          }
        }
        if (next.length === 0) break;
        // A whole level can be thousands of rows; opening it in one go mounts
        // them all inside one long task. A few hundred at a time, with a paint
        // between, keeps the window answering while the tree grows.
        for (let at = 0; at < next.length; at += SWEEP_COMMIT) {
          const chunk = next.slice(at, at + SWEEP_COMMIT);
          setOpen((prev) => {
            const merged = new Set(prev);
            for (const folder of chunk) merged.add(folder);
            return merged;
          });
          // No paint is owed after the last one; it is the next chunk that
          // needs this one on screen first.
          if (at + SWEEP_COMMIT < next.length) {
            await new Promise((resolve) => window.setTimeout(resolve, 0));
          }
        }
        level = next;
      }
      persistOpen(added);
      return added;
    },
    [persistOpen, readMany],
  );

  /** Folds every folder below `path` away, leaving `path` itself open. */
  const collapseUnder = (path: string) => {
    const key = folderKey(path);
    const next = new Set(open);
    for (const other of next) {
      if (underFolder(key, folderKey(other))) next.delete(other);
    }
    if (next.size === open.size) return;
    setOpen(next);
    storeTreeOpen([...next]);
  };

  /** The ⋯ menu's 全部展开: every root, with everything under it. */
  const expandAll = useCallback(async () => {
    const sweeps = await Promise.all(roots.map((root) => expandUnder(root)));
    persistOpen(sweeps.flatMap((one) => [...one]));
  }, [roots, expandUnder, persistOpen]);

  const collapseAll = () => {
    if (open.size === 0) return;
    setOpen(new Set());
    storeTreeOpen([]);
  };

  /**
   * A folder picked rather than typed: the same dialog the open button uses,
   * asking for a folder instead of workbooks.
   */
  const addRoot = async () => {
    try {
      const picked = await openFolderDialog({ directory: true, multiple: false });
      if (typeof picked !== "string") return;
      if (roots.some((root) => folderKey(root) === folderKey(picked))) return;
      setRoots(storeTreeRoots([...roots, picked]));
      // Adding a root is asking to look inside it, so it opens at once.
      const next = new Set(open);
      next.add(picked);
      setOpen(next);
      storeTreeOpen([...next]);
      void load(picked);
    } catch {
      // A dialog that cannot open leaves the tree with what it had.
    }
  };

  const removeRoot = (path: string) =>
    setRoots(storeTreeRoots(roots.filter((root) => root !== path)));

  /**
   * The row's path without the root it sits under — what a command run from
   * that root expects. A row always sits under one, but a path that somehow
   * does not still has to name something, so it falls back to itself.
   */
  const relativePath = (path: string) => relativeUnderRoots(roots, path) ?? path;

  /** Puts one form of a row's path on the clipboard, and says how it went. */
  const copy = (text: string) => {
    void copyText(text).then((ok) =>
      ok ? toast.success(t("toast.copied")) : toast.error(t("toast.copyFailed")),
    );
  };

  /** What the row menus may do on the tree's behalf. */
  const menuActions: TreeMenuActions = {
    copy,
    relativePath,
    refreshFolder,
    refreshSearch,
    startRename,
    removeRoot,
  };

  /** The rows' menus, bound to this tree's state. */
  const menus: TreeRowsProps["menus"] = {
    copyMenu: (path, file) => copyMenu(t, path, file, menuActions),
    workbookMenu: (path, collapseFolder, refresh) =>
      workbookMenu(t, path, collapseFolder, menuActions, refresh),
    folderMenu: (path, fold, refresh) => folderMenu(t, path, fold, menuActions, refresh),
    foldItems: (fold) => foldItems(t, fold),
  };

  /** The rows' state and callbacks, gathered once for the row module. */
  const rows: TreeRowsProps = {
    t,
    data: {
      nodes,
      open,
      names,
      renaming,
      draft,
      folded,
      currentPath,
      selectedPath,
      clickExpands,
      hideFiles,
      listRef,
      cancelled,
    },
    actions: {
      toggle,
      expandUnder: (path) => void expandUnder(path),
      collapseUnder,
      toggleFold,
      startRename,
      commitRename,
      cancelRename,
      removeRoot,
      refreshFolder,
      refreshSearch,
      onOpenFile,
      onSelectFolder,
      setDraft,
      searchFold,
    },
    menus,
  };

  /** The pruned tree the results are drawn from. */
  const foundByRoot = pruneToTree(results);

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <header className="flex shrink-0 items-center gap-1 px-2 py-1">
        {searching ? (
          <div className="relative min-w-0 flex-1">
            {busy ? (
              <Loader2 className="pointer-events-none absolute top-1/2 left-1.5 size-3 -translate-y-1/2 animate-spin text-muted-foreground" />
            ) : (
              <Search className="pointer-events-none absolute top-1/2 left-1.5 size-3 -translate-y-1/2 text-muted-foreground" />
            )}
            <Input
              autoFocus
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              // Escape empties the box first and only then leaves it, so a
              // mistyped word costs one press rather than two.
              onKeyDown={(event) => {
                if (event.key !== "Escape") return;
                if (query !== "") setQuery("");
                else setSearching(false);
              }}
              placeholder={t("tree.search")}
              aria-label={t("tree.search")}
              className="h-6 pl-5 text-[13px] select-text"
            />
          </div>
        ) : (
          <span className={cn(HEAD, "min-w-0 flex-1 truncate")}>{t("tree.title")}</span>
        )}
        <div className="flex items-center gap-0.5">
          {searching ? (
            <Hint label={t("tree.closeSearch")}>
              <button
                type="button"
                aria-label={t("tree.closeSearch")}
                onClick={() => {
                  setQuery("");
                  setSearching(false);
                }}
                className={HEAD_ACTION}
              >
                <X className="size-3" />
              </button>
            </Hint>
          ) : (
            <>
              <Hint label={t("tree.search")}>
                <button
                  type="button"
                  aria-label={t("tree.search")}
                  onClick={() => setSearching(true)}
                  disabled={roots.length === 0}
                  className={cn(HEAD_ACTION, "disabled:pointer-events-none disabled:opacity-40")}
                >
                  <Search className="size-3" />
                </button>
              </Hint>
              {/* The start page's tree has no workbook on screen to point at, so
                  it offers no locate at all. */}
              {currentPath !== null && (
                <Hint label={t("tree.locate")}>
                  <button
                    type="button"
                    aria-label={t("tree.locate")}
                    onClick={locate}
                    disabled={!canLocate}
                    className={cn(HEAD_ACTION, "disabled:pointer-events-none disabled:opacity-40")}
                  >
                    <LocateFixed className="size-3" />
                  </button>
                </Hint>
              )}
              <Hint label={t("tree.refresh")}>
                <button
                  type="button"
                  aria-label={t("tree.refresh")}
                  onClick={refresh}
                  className={HEAD_ACTION}
                >
                  <RotateCw className="size-3" />
                </button>
              </Hint>
              <Hint label={t("tree.addRoot")}>
                <button
                  type="button"
                  aria-label={t("tree.addRoot")}
                  onClick={() => void addRoot()}
                  className={HEAD_ACTION}
                >
                  <Plus className="size-3" />
                </button>
              </Hint>
              {/* Folding the whole tree belongs to the tree. The auto-locate
                  switch sits below it on every tree, the start page's
                  included: the copy that opens a workbook first has to be able
                  to set it, and the setting outlives the tree that set it. */}
              <DropdownMenu>
                <Hint label={t("tree.more")}>
                  <DropdownMenuTrigger asChild>
                    <button type="button" aria-label={t("tree.more")} className={HEAD_ACTION}>
                      <EllipsisVertical className="size-3" />
                    </button>
                  </DropdownMenuTrigger>
                </Hint>
                <DropdownMenuContent align="end" className="min-w-48">
                  <DropdownMenuItem
                    className="text-xs"
                    icon={<UnfoldVertical className="size-3" />}
                    disabled={roots.length === 0}
                    onSelect={() => void expandAll()}
                  >
                    {t("tree.expandAll")}
                  </DropdownMenuItem>
                  <DropdownMenuItem
                    className="text-xs"
                    icon={<FoldVertical className="size-3" />}
                    disabled={roots.length === 0}
                    onSelect={collapseAll}
                  >
                    {t("tree.collapseAll")}
                  </DropdownMenuItem>
                  <DropdownMenuSeparator />
                  <DropdownMenuCheckboxItem
                    className="text-xs"
                    checked={autoLocate}
                    onCheckedChange={(checked) => {
                      const next = checked === true;
                      setAutoLocate(next);
                      storeTreeAutoLocate(next);
                    }}
                  >
                    {t("tree.autoLocate")}
                  </DropdownMenuCheckboxItem>
                </DropdownMenuContent>
              </DropdownMenu>
            </>
          )}
        </div>
      </header>
      {/* The list is as wide as its widest row: a deep folder's indent and a
          long name both run past the panel's edge, and the list scrolls
          sideways to reach them rather than cutting the row off where the
          panel does. */}
      <div ref={listRef} className="min-h-0 flex-1 overflow-auto pb-1">
        {query.trim() !== "" ? (
          results.length === 0 ? (
            <p className="px-2 py-1 text-xs text-muted-foreground">
              {busy ? t("tree.searching") : t("tree.noMatch")}
            </p>
          ) : (
            <ul className="w-max min-w-full">
              {roots.map((root) => {
                const node = foundByRoot.get(root);
                return node ? searchRootRow(rows, root, node) : null;
              })}
            </ul>
          )
        ) : roots.length === 0 ? (
          <p className="px-2 py-1 text-xs text-muted-foreground">{t("tree.empty")}</p>
        ) : (
          <ul className="w-max min-w-full">
            {roots.map((root) => folderRow(rows, root, 0, true))}
          </ul>
        )}
      </div>
    </div>
  );
}
