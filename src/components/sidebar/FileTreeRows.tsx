import type { ReactNode, RefObject } from "react";
import { openPath } from "@tauri-apps/plugin-opener";
import { toast } from "sonner";
import {
  ChevronDown,
  ChevronRight,
  FileSpreadsheet,
  Folder,
  FolderOpen,
  Pencil,
  RotateCw,
  X,
} from "lucide-react";
import type { TFunction } from "i18next";

import { Hint } from "@/components/shared/Hint";
import {
  ContextMenu,
  ContextMenuContent,
  ContextMenuItem,
  ContextMenuSeparator,
  ContextMenuTrigger,
} from "@/components/ui/context-menu";
import { Input } from "@/components/ui/input";
import { fileName, folderKey, folderName } from "@/lib/data/recent";
import type { FoundFile } from "@/lib/data/fileTree";
import type { DirEntry } from "@/lib/data/fileTree";
import { cn } from "@/lib/ui/utils";
import {
  ACTION,
  LINK,
  childKey,
  type FoldActions,
  type Node,
  type SearchNode,
} from "@/components/sidebar/FileTreeModel";

/** The state and callbacks every row draws from. */
export interface TreeRowsProps {
  t: TFunction;
  data: {
    nodes: Map<string, Node>;
    open: Set<string>;
    names: Record<string, string>;
    /** The root whose name is being typed, and what the box holds meanwhile. */
    renaming: string | null;
    draft: string;
    /** The result folders folded away. */
    folded: Set<string>;
    currentPath: string | null;
    /** The folder the page is showing below, highlighted as selected. */
    selectedPath: string | null;
    /** Whether a click on a folder also folds it open, the workbook tree's habit. */
    clickExpands?: boolean;
    /** Whether the tree draws folders only — the page beside it lists the files. */
    hideFiles: boolean;
    /** The list's scroller, so a located row can be brought into the fold. */
    listRef: RefObject<HTMLDivElement | null>;
    /** Escape ends the edit without saving, though the box then also loses focus. */
    cancelled: RefObject<boolean>;
  };
  actions: {
    toggle: (path: string) => void;
    expandUnder: (path: string) => void;
    collapseUnder: (path: string) => void;
    toggleFold: (key: string) => void;
    startRename: (path: string) => void;
    commitRename: (path: string) => void;
    cancelRename: () => void;
    removeRoot: (path: string) => void;
    refreshFolder: (path: string) => void;
    refreshSearch: () => void;
    onOpenFile: (path: string) => void;
    setDraft: (value: string) => void;
    /** The row's click selects its folder for the page below it. */
    onSelectFolder?: (path: string) => void;
    /** The folding a folder of the results offers, over the search tree's keys. */
    searchFold: (key: string, node: SearchNode, expanded: boolean) => FoldActions;
  };
  menus: {
    copyMenu: (path: string, file: boolean) => ReactNode;
    workbookMenu: (path: string, collapseFolder: () => void, refresh?: () => void) => ReactNode;
    folderMenu: (path: string, fold: FoldActions, refresh?: () => void) => ReactNode;
    foldItems: (fold: FoldActions) => ReactNode;
  };
}

/** One folder's row, with everything under it when it is open. */
export function folderRow(props: TreeRowsProps, path: string, depth: number, root: boolean) {
  const { t, data, actions, menus } = props;
  const { nodes, open, names, renaming, draft, listRef, cancelled, selectedPath } = data;
  const node = nodes.get(path);
  const expanded = open.has(path);
  const selected = selectedPath === path;
  /**
   * A folder with nothing to show under it is a leaf, not an expandable row:
   * with files hidden, a folder of only workbooks is exactly that. Until the
   * listing is in, the chevron stays — there is no way to know before reading.
   */
  const canExpand =
    node === undefined ||
    node.state !== "ready" ||
    node.entries.some((entry) => !data.hideFiles || entry.dir);
  const fold: FoldActions = {
    expanded,
    toggle: () => actions.toggle(path),
    expand: () => actions.expandUnder(path),
    collapse: () => actions.collapseUnder(path),
  };
  const Chevron = expanded ? ChevronDown : ChevronRight;
  const Face = expanded ? FolderOpen : Folder;
  const alias = root ? names[folderKey(path)] : undefined;
  const editing = root && renaming === path;
  const label = t("tree.renameRoot", { name: fileName(path) });
  const head = (
    <div
      className={cn(
        "group flex items-center rounded-sm pr-0.5",
        selected
          ? "bg-[#107C41]/15 font-medium ring-1 ring-[#107C41]/50 ring-inset"
          : "hover:bg-accent/50",
      )}
      data-current={selected || undefined}
      style={{ paddingLeft: 4 + depth * 12 }}
    >
      {editing ? (
        <span className="flex min-w-0 flex-1 items-center gap-1 px-1.5 py-1.5 text-[13px]">
          <Chevron className="size-3 shrink-0 text-muted-foreground" />
          <Face className="size-3.5 shrink-0 text-muted-foreground" />
          <Input
            autoFocus
            data-rename
            value={draft}
            placeholder={fileName(path)}
            aria-label={label}
            onChange={(event) => actions.setDraft(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === "Enter") actions.commitRename(path);
              else if (event.key === "Escape") actions.cancelRename();
            }}
            onBlur={(event) => {
              if (cancelled.current) {
                cancelled.current = false;
                return;
              }
              // The menu takes focus back as it closes; that is not the
              // reader leaving the box.
              if (
                event.relatedTarget instanceof Element &&
                event.relatedTarget.closest("[data-slot='context-menu-content']")
              ) {
                return;
              }
              actions.commitRename(path);
            }}
            className="h-5 min-w-0 flex-1 px-1.5 text-[13px] select-text"
          />
        </span>
      ) : (
        <>
          {canExpand ? (
            <button
              type="button"
              onClick={() => actions.toggle(path)}
              aria-expanded={expanded}
              aria-label={expanded ? t("tree.collapse") : t("tree.expand")}
              className="flex size-4 shrink-0 items-center justify-center rounded-sm text-muted-foreground hover:bg-accent"
            >
              <Chevron className="size-3 shrink-0" />
            </button>
          ) : (
            <span className="flex size-4 shrink-0 items-center justify-center">
              <span className="size-3" />
            </span>
          )}
          <button
            type="button"
            onClick={() => {
              // The start page's tree selects on one click; its folders fold
              // and unfold from the chevron or a double click, as a file
              // manager does. The workbook's tree has no page to select for,
              // so a click there also folds — and the folder is remembered
              // either way as where the next open dialog starts.
              if (actions.onSelectFolder) actions.onSelectFolder(path);
              if (canExpand && (data.clickExpands || !actions.onSelectFolder)) {
                actions.toggle(path);
              }
            }}
            onDoubleClick={() => {
              if (actions.onSelectFolder && !data.clickExpands && canExpand) {
                actions.toggle(path);
              }
            }}
            className="flex min-w-0 flex-1 items-center gap-1 px-1.5 py-1.5 text-left text-[13px]"
            title={path}
          >
            <Face className="size-3.5 shrink-0 text-muted-foreground" />
            <span className="whitespace-nowrap">{alias ?? fileName(path)}</span>
          </button>
        </>
      )}
      {root && !editing && (
        <Hint label={label}>
          <button
            type="button"
            aria-label={label}
            onClick={() => actions.startRename(path)}
            className={ACTION}
          >
            <Pencil className="size-3" />
          </button>
        </Hint>
      )}
      {root && (
        <Hint label={t("tree.removeRoot", { name: fileName(path) })}>
          <button
            type="button"
            aria-label={t("tree.removeRoot", { name: fileName(path) })}
            onClick={() => actions.removeRoot(path)}
            className={ACTION}
          >
            <X className="size-3" />
          </button>
        </Hint>
      )}
    </div>
  );
  return (
    <li key={path}>
      {root ? (
        <ContextMenu>
          <ContextMenuTrigger asChild>{head}</ContextMenuTrigger>
          <ContextMenuContent
            className="min-w-40"
            // The row's rename box is left unfocused while the menu holds
            // focus, so it is focused here instead of handing focus back.
            onCloseAutoFocus={(event) => {
              event.preventDefault();
              requestAnimationFrame(() => {
                listRef.current?.querySelector<HTMLInputElement>("[data-rename]")?.focus();
              });
            }}
          >
            <ContextMenuItem
              icon={<FolderOpen className="size-3" />}
              onSelect={() => void openPath(path).catch(() => toast.error(t("toast.openFailed")))}
            >
              {t("tree.openInExplorer")}
            </ContextMenuItem>
            <ContextMenuItem
              icon={<RotateCw className="size-3" />}
              onSelect={() => actions.refreshFolder(path)}
            >
              {t("tree.refresh")}
            </ContextMenuItem>
            <ContextMenuSeparator />
            {menus.foldItems(fold)}
            <ContextMenuSeparator />
            {menus.copyMenu(path, false)}
            <ContextMenuSeparator />
            <ContextMenuItem
              icon={<Pencil className="size-3" />}
              onSelect={() => actions.startRename(path)}
            >
              {t("tree.rename")}
            </ContextMenuItem>
            <ContextMenuSeparator />
            <ContextMenuItem
              icon={<X className="size-3" />}
              onSelect={() => actions.removeRoot(path)}
            >
              {t("tree.removeRootItem")}
            </ContextMenuItem>
          </ContextMenuContent>
        </ContextMenu>
      ) : (
        <ContextMenu>
          <ContextMenuTrigger asChild>{head}</ContextMenuTrigger>
          {menus.folderMenu(path, fold, () => actions.refreshFolder(path))}
        </ContextMenu>
      )}
      {/* A renamed root keeps the real name and where it lives in sight, one
          level in, in the same grey the root row itself wears unnamed. */}
      {root && alias !== undefined && !editing && (
        <div
          title={path}
          className="flex min-w-0 items-center gap-1 py-0.5 pr-1 text-xs text-muted-foreground"
          style={{ paddingLeft: 16 + (depth + 1) * 12 }}
        >
          <span className="whitespace-nowrap">{fileName(path)}</span>
          <span className="min-w-0 flex-1 whitespace-nowrap">{folderName(path)}</span>
        </div>
      )}
      {expanded && canExpand && (
        <ul>
          {node === undefined || node.state === "loading" ? (
            <li
              className="px-1.5 py-1.5 text-xs text-muted-foreground"
              style={{ paddingLeft: 22 + depth * 12 }}
            >
              {t("tree.loading")}
            </li>
          ) : node.state === "error" ? (
            <li style={{ paddingLeft: 22 + depth * 12 }}>
              <Hint label={node.message}>
                <span className="block truncate px-1.5 py-1.5 text-xs text-destructive">
                  {t("tree.error")}
                </span>
              </Hint>
            </li>
          ) : (
            node.entries
              .filter((entry) => !data.hideFiles || entry.dir)
              .map((entry) =>
                entry.dir
                  ? folderRow(props, entry.path, depth + 1, false)
                  : fileRow(props, entry, depth + 1, fold.toggle),
              )
          )}
        </ul>
      )}
    </li>
  );
}

/** One workbook's row in the real tree. */
export function fileRow(
  props: TreeRowsProps,
  entry: DirEntry,
  depth: number,
  collapseFolder: () => void,
) {
  const { data, actions, menus } = props;
  const current =
    data.currentPath !== null && folderKey(data.currentPath) === folderKey(entry.path);
  return (
    <li key={entry.path}>
      <ContextMenu>
        <ContextMenuTrigger asChild>
          <button
            type="button"
            onClick={() => actions.onOpenFile(entry.path)}
            title={entry.path}
            data-current={current || undefined}
            className={cn(
              "flex w-full min-w-0 items-center gap-1 rounded-sm px-1.5 py-1.5 text-left text-[13px] transition-colors hover:bg-accent/50 hover:underline",
              LINK,
              current && "bg-[#107C41]/15 font-medium ring-1 ring-[#107C41]/50 ring-inset",
            )}
            style={{ paddingLeft: 16 + depth * 12 }}
          >
            <FileSpreadsheet className="size-3.5 shrink-0" />
            <span className="whitespace-nowrap">{entry.name}</span>
          </button>
        </ContextMenuTrigger>
        {menus.workbookMenu(entry.path, collapseFolder)}
      </ContextMenu>
    </li>
  );
}

/** A workbook the search matched, hung at the depth its folder sits at. */
export function foundRow(
  props: TreeRowsProps,
  found: FoundFile,
  depth: number,
  collapseFolder: () => void,
) {
  const { data, actions, menus } = props;
  const current =
    data.currentPath !== null && folderKey(data.currentPath) === folderKey(found.path);
  return (
    <li key={found.path}>
      <ContextMenu>
        <ContextMenuTrigger asChild>
          <button
            type="button"
            onClick={() => actions.onOpenFile(found.path)}
            title={found.path}
            className={cn(
              "flex w-full min-w-0 items-center gap-1 rounded-sm px-1.5 py-1.5 text-left text-[13px] transition-colors hover:bg-accent/50 hover:underline",
              LINK,
              current && "bg-[#107C41]/15 font-medium ring-1 ring-[#107C41]/50 ring-inset",
            )}
            style={{ paddingLeft: 16 + depth * 12 }}
          >
            <FileSpreadsheet className="size-3.5 shrink-0" />
            <span className="whitespace-nowrap">{found.name}</span>
          </button>
        </ContextMenuTrigger>
        {menus.workbookMenu(found.path, collapseFolder, actions.refreshSearch)}
      </ContextMenu>
    </li>
  );
}

/**
 * A folder the search passed through, drawn as the tree draws one: the
 * matches read where they live, not as one flat list that hides which
 * document belongs to which project.
 */
export function searchFolderRow(
  props: TreeRowsProps,
  name: string,
  node: SearchNode,
  depth: number,
  key: string,
) {
  const { t, data, actions, menus } = props;
  const expanded = !data.folded.has(key);
  const selected = data.selectedPath === key;
  /** Nothing visible under it — with files hidden, a chain of only matches. */
  const canExpand = node.folders.size > 0 || (!data.hideFiles && node.files.length > 0);
  const Chevron = expanded && canExpand ? ChevronDown : ChevronRight;
  const Face = expanded ? FolderOpen : Folder;
  return (
    <li key={key}>
      <ContextMenu>
        <ContextMenuTrigger asChild>
          <div
            className={cn(
              "flex items-center rounded-sm",
              selected
                ? "bg-[#107C41]/15 font-medium ring-1 ring-[#107C41]/50 ring-inset"
                : "hover:bg-accent/50",
            )}
            data-current={selected || undefined}
            style={{ paddingLeft: 4 + depth * 12 }}
          >
            {canExpand ? (
              <button
                type="button"
                onClick={() => actions.toggleFold(key)}
                aria-expanded={expanded}
                aria-label={expanded ? t("tree.collapse") : t("tree.expand")}
                className="flex size-4 shrink-0 items-center justify-center rounded-sm text-muted-foreground hover:bg-accent"
              >
                <Chevron className="size-3 shrink-0" />
              </button>
            ) : (
              <span className="flex size-4 shrink-0 items-center justify-center">
                <span className="size-3" />
              </span>
            )}
            <button
              type="button"
              onClick={() => {
                if (actions.onSelectFolder) actions.onSelectFolder(key);
                if (canExpand && (data.clickExpands || !actions.onSelectFolder)) {
                  actions.toggleFold(key);
                }
              }}
              onDoubleClick={() => {
                if (actions.onSelectFolder && !data.clickExpands && canExpand) {
                  actions.toggleFold(key);
                }
              }}
              title={key}
              className="flex min-w-0 flex-1 items-center gap-1 px-1.5 py-1.5 text-left text-[13px]"
            >
              <Face className="size-3.5 shrink-0 text-muted-foreground" />
              <span className="whitespace-nowrap">{name}</span>
            </button>
          </div>
        </ContextMenuTrigger>
        {menus.folderMenu(key, actions.searchFold(key, node, expanded), actions.refreshSearch)}
      </ContextMenu>
      {expanded && canExpand && (
        <ul>
          {[...node.folders].map(([childName, child]) =>
            searchFolderRow(props, childName, child, depth + 1, childKey(key, childName)),
          )}
          {!data.hideFiles &&
            node.files.map((file) =>
              foundRow(props, file, depth + 1, () => actions.toggleFold(key)),
            )}
        </ul>
      )}
    </li>
  );
}

/** A root the search found something under, with its own name and where it is. */
export function searchRootRow(props: TreeRowsProps, root: string, node: SearchNode) {
  const { t, data, actions, menus } = props;
  const expanded = !data.folded.has(root);
  const selected = data.selectedPath === root;
  /** Nothing visible under it — with files hidden, a chain of only matches. */
  const canExpand = node.folders.size > 0 || (!data.hideFiles && node.files.length > 0);
  const Chevron = expanded && canExpand ? ChevronDown : ChevronRight;
  const Face = expanded ? FolderOpen : Folder;
  return (
    <li key={root}>
      <ContextMenu>
        <ContextMenuTrigger asChild>
          <div
            className={cn(
              "flex items-center rounded-sm",
              selected
                ? "bg-[#107C41]/15 font-medium ring-1 ring-[#107C41]/50 ring-inset"
                : "hover:bg-accent/50",
            )}
            data-current={selected || undefined}
            style={{ paddingLeft: 4 }}
          >
            {canExpand ? (
              <button
                type="button"
                onClick={() => actions.toggleFold(root)}
                aria-expanded={expanded}
                aria-label={expanded ? t("tree.collapse") : t("tree.expand")}
                className="flex size-4 shrink-0 items-center justify-center rounded-sm text-muted-foreground hover:bg-accent"
              >
                <Chevron className="size-3 shrink-0" />
              </button>
            ) : (
              <span className="flex size-4 shrink-0 items-center justify-center">
                <span className="size-3" />
              </span>
            )}
            <button
              type="button"
              onClick={() => {
                if (actions.onSelectFolder) actions.onSelectFolder(root);
                if (canExpand && (data.clickExpands || !actions.onSelectFolder)) {
                  actions.toggleFold(root);
                }
              }}
              onDoubleClick={() => {
                if (actions.onSelectFolder && !data.clickExpands && canExpand) {
                  actions.toggleFold(root);
                }
              }}
              title={root}
              className="flex min-w-0 flex-1 items-center gap-1 px-1.5 py-1.5 text-left text-[13px]"
            >
              <Face className="size-3.5 shrink-0 text-muted-foreground" />
              <span className="whitespace-nowrap">
                {data.names[folderKey(root)] ?? fileName(root)}
              </span>
              <span className="min-w-0 flex-1 whitespace-nowrap text-[11px] text-muted-foreground">
                {folderName(root)}
              </span>
            </button>
          </div>
        </ContextMenuTrigger>
        {menus.folderMenu(root, actions.searchFold(root, node, expanded), actions.refreshSearch)}
      </ContextMenu>
      {expanded && canExpand && (
        <ul>
          {[...node.folders].map(([name, child]) =>
            searchFolderRow(props, name, child, 1, childKey(root, name)),
          )}
          {!data.hideFiles &&
            node.files.map((file) => foundRow(props, file, 1, () => actions.toggleFold(root)))}
        </ul>
      )}
    </li>
  );
}
