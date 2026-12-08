import { invoke } from "@tauri-apps/api/core";
import { openPath, revealItemInDir } from "@tauri-apps/plugin-opener";
import { toast } from "sonner";
import {
  AppWindow,
  ChevronDown,
  ChevronUp,
  Copy,
  FoldVertical,
  FolderOpen,
  RotateCw,
  SquareArrowOutUpRight,
  UnfoldVertical,
} from "lucide-react";
import type { TFunction } from "i18next";

import {
  ContextMenuContent,
  ContextMenuItem,
  ContextMenuSeparator,
  ContextMenuSub,
  ContextMenuSubContent,
  ContextMenuSubTrigger,
} from "@/components/ui/context-menu";
import { fileName } from "@/lib/data/recent";
import { parentOf, type FoldActions } from "@/components/sidebar/FileTreeModel";
import { OpenWithMenu } from "@/components/shared/OpenWithMenu";

/** What the row menus may do on the tree's behalf. */
export interface TreeMenuActions {
  /** Puts one form of a row's path on the clipboard, and says how it went. */
  copy: (text: string) => void;
  /** The row's path without the root it sits under. */
  relativePath: (path: string) => string;
  /** Reads one folder and every open folder under it again. */
  refreshFolder: (path: string) => void;
  /** The filtered view's own refresh: the same query, swept again. */
  refreshSearch: () => void;
  startRename: (path: string) => void;
  removeRoot: (path: string) => void;
}

/**
 * The copy submenu every row carries. A folder has no file name of its own to
 * offer, so only a workbook's menu passes `file`.
 */
export function copyMenu(t: TFunction, path: string, file: boolean, actions: TreeMenuActions) {
  return (
    <ContextMenuSub>
      <ContextMenuSubTrigger icon={<Copy className="size-3" />}>
        {t("tree.copy")}
      </ContextMenuSubTrigger>
      <ContextMenuSubContent className="min-w-40">
        {file && (
          <ContextMenuItem onSelect={() => actions.copy(fileName(path))}>
            {t("tree.copyName")}
          </ContextMenuItem>
        )}
        <ContextMenuItem onSelect={() => actions.copy(path)}>{t("tree.copyPath")}</ContextMenuItem>
        <ContextMenuItem onSelect={() => actions.copy(actions.relativePath(path))}>
          {t("tree.copyRelativePath")}
        </ContextMenuItem>
      </ContextMenuSubContent>
    </ContextMenuSub>
  );
}

/**
 * The menu a workbook's row offers: its own program, a window of its own,
 * reading its folder again, folding that folder, what to copy, where it
 * lives. A long listing can leave no folder row in sight, so the file itself
 * has to be able to put its folder away — and the same goes for reading it
 * again, which is what a workbook added beside it needs: reaching the
 * folder's own menu would mean folding it first, and losing the place in the
 * listing.
 */
export function workbookMenu(
  t: TFunction,
  path: string,
  collapseFolder: () => void,
  actions: TreeMenuActions,
  refresh: () => void = () => actions.refreshFolder(parentOf(path)),
) {
  return (
    <ContextMenuContent className="min-w-40">
      <OpenWithMenu
        t={t}
        path={path}
        trigger={t("tree.openWith")}
        defaultLabel={t("tree.openWithDefault")}
        icon={<AppWindow className="size-3" />}
      />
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
      <ContextMenuItem icon={<RotateCw className="size-3" />} onSelect={refresh}>
        {t("tree.refresh")}
      </ContextMenuItem>
      <ContextMenuSeparator />
      <ContextMenuItem icon={<ChevronUp className="size-3" />} onSelect={collapseFolder}>
        {t("tree.collapseParent")}
      </ContextMenuItem>
      <ContextMenuSeparator />
      {copyMenu(t, path, true, actions)}
      <ContextMenuSeparator />
      <ContextMenuItem
        icon={<FolderOpen className="size-3" />}
        onSelect={() => void revealItemInDir(path).catch(() => toast.error(t("toast.openFailed")))}
      >
        {t("tree.openLocation")}
      </ContextMenuItem>
    </ContextMenuContent>
  );
}

/**
 * The folding block a folder's menu carries: the row itself — opened or
 * folded, whichever it is not — then every folder below it.
 */
export function foldItems(t: TFunction, fold: FoldActions) {
  return (
    <>
      <ContextMenuItem
        icon={fold.expanded ? <ChevronUp className="size-3" /> : <ChevronDown className="size-3" />}
        onSelect={fold.toggle}
      >
        {fold.expanded ? t("tree.collapse") : t("tree.expand")}
      </ContextMenuItem>
      <ContextMenuItem icon={<UnfoldVertical className="size-3" />} onSelect={fold.expand}>
        {t("tree.expandSubtree")}
      </ContextMenuItem>
      <ContextMenuItem icon={<FoldVertical className="size-3" />} onSelect={fold.collapse}>
        {t("tree.collapseSubtree")}
      </ContextMenuItem>
    </>
  );
}

/**
 * The menu a folder's row offers: the folder in the file manager, the way to
 * read it again, then what to open, fold and copy. `refresh` is what reading
 * it again means for this row: the folder's own listing in the tree, the
 * sweep in the filtered view.
 */
export function folderMenu(
  t: TFunction,
  path: string,
  fold: FoldActions,
  actions: TreeMenuActions,
  refresh?: () => void,
) {
  return (
    <ContextMenuContent className="min-w-40">
      <ContextMenuItem
        icon={<FolderOpen className="size-3" />}
        onSelect={() => void openPath(path).catch(() => toast.error(t("toast.openFailed")))}
      >
        {t("tree.openInExplorer")}
      </ContextMenuItem>
      {refresh && (
        <ContextMenuItem icon={<RotateCw className="size-3" />} onSelect={refresh}>
          {t("tree.refresh")}
        </ContextMenuItem>
      )}
      <ContextMenuSeparator />
      {foldItems(t, fold)}
      <ContextMenuSeparator />
      {copyMenu(t, path, false, actions)}
    </ContextMenuContent>
  );
}
