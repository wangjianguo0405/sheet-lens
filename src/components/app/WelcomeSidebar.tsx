import {
  Clock,
  Download,
  FileSpreadsheet,
  FolderTree,
  PanelLeftClose,
  PanelLeftOpen,
  Settings,
  Star,
} from "lucide-react";
import { useEffect, useRef, useState, type ReactNode } from "react";
import { useTranslation } from "react-i18next";

import { FileTree } from "@/components/sidebar/FileTree";
import { Hint } from "@/components/shared/Hint";
import { Button } from "@/components/ui/button";
import { Popover, PopoverContent, PopoverTrigger } from "@/components/ui/popover";
import { cn } from "@/lib/ui/utils";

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

/**
 * The start page's left column, folded to an icon rail or open with the two
 * lists and the folder tree. The rail's tree icon opens the tree beside
 * itself, like a submenu, rather than unfolding the whole column.
 */
export function WelcomeSidebar({
  collapsed,
  onCollapse,
  onExpand,
  list,
  onShowList,
  folder,
  onSelectFolder,
  onOpenRecent,
  treeShown,
  width,
  onOpenSettings,
  onOpenUpdates,
  recentCount,
  pinnedCount,
  updateAvailable,
  onTreeRefresh,
}: {
  collapsed: boolean;
  onCollapse: () => void;
  onExpand: () => void;
  /** Which of the sidebar's two lists the table shows. */
  list: "recent" | "pinned";
  onShowList: (list: "recent" | "pinned") => void;
  /** The folder the table is showing; null for the recent and pinned lists. */
  folder: string | null;
  onSelectFolder: (path: string) => void;
  onOpenRecent: (path: string) => void;
  /** Whether the open column draws the folder tree. */
  treeShown: boolean;
  width: number;
  onOpenSettings: () => void;
  onOpenUpdates: () => void;
  recentCount: number;
  pinnedCount: number;
  /** Whether an update is available, downloading or downloaded; the mark says so. */
  updateAvailable: boolean;
  /** A folder the tree just read again, so the table can read it again too. */
  onTreeRefresh?: (path: string) => void;
}) {
  const { t } = useTranslation();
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

  if (collapsed) {
    return (
      <aside className="flex w-12 shrink-0 flex-col items-center gap-1 border-r border-border bg-sidebar py-2">
        <Hint label={t("welcome.expandSidebar")}>
          <Button
            size="sm"
            variant="ghost"
            className="h-7 w-7 p-0"
            aria-label={t("welcome.expandSidebar")}
            onClick={onExpand}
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
            onClick={() => onShowList("recent")}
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
            onClick={() => onShowList("pinned")}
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
                  onSelectFolder(path);
                  setTreeOpen(false);
                }}
                selectedPath={folder}
                hideFiles
                onRefreshed={onTreeRefresh}
              />
            </div>
          </PopoverContent>
        </Popover>
        <div className="mt-auto flex flex-col items-center gap-1">
          {updateAvailable && (
            <Hint label={t("toolbar.updateAvailable")}>
              <Button
                size="sm"
                variant="ghost"
                className="relative h-8 w-8 p-0 text-[#107C41]"
                aria-label={t("toolbar.updateAvailable")}
                onClick={onOpenUpdates}
              >
                <Download className="size-4" />
                <span className="absolute top-1 right-1 size-1.5 rounded-full bg-[#107C41]" />
              </Button>
            </Hint>
          )}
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
    );
  }

  return (
    <aside className="flex shrink-0 flex-col border-r border-border bg-sidebar" style={{ width }}>
      <div className="flex items-center gap-2 px-3 py-2.5">
        <FileSpreadsheet className="size-4 text-muted-foreground/70" />
        <span className="text-sm font-semibold">SheetLens</span>
        <Hint label={t("welcome.collapseSidebar")}>
          <Button
            size="sm"
            variant="ghost"
            className="mt-0 ml-auto h-6 w-6 p-0"
            aria-label={t("welcome.collapseSidebar")}
            onClick={onCollapse}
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
          count={recentCount}
          onClick={() => onShowList("recent")}
        />
        <SideItem
          active={folder === null && list === "pinned"}
          icon={<Star className="size-3.5" />}
          label={t("welcome.favorites")}
          count={pinnedCount}
          onClick={() => onShowList("pinned")}
        />
      </nav>
      {treeShown && (
        <div className="flex min-h-0 flex-1 flex-col border-t border-border pt-1">
          <FileTree
            currentPath={null}
            onOpenFile={onOpenRecent}
            onSelectFolder={onSelectFolder}
            selectedPath={folder}
            hideFiles
            onRefreshed={onTreeRefresh}
          />
        </div>
      )}
      {/* The foot of the column: the app's own row, opening the settings —
        the way WPS keeps its account strip at the foot of its sidebar. */}
      <div className="mt-auto flex items-center gap-1 border-t border-border p-2">
        <button
          type="button"
          aria-label={t("settings.title")}
          onClick={onOpenSettings}
          className="flex min-w-0 flex-1 items-center gap-2 rounded-sm px-2 py-1.5 text-left text-xs text-muted-foreground transition-colors hover:bg-accent/60 hover:text-foreground"
        >
          <span className="flex size-5 shrink-0 items-center justify-center rounded-full bg-[#107C41] text-white">
            <FileSpreadsheet className="size-3" />
          </span>
          <span className="min-w-0 flex-1 truncate font-medium">SheetLens</span>
        </button>
        {updateAvailable && (
          <Hint label={t("toolbar.updateAvailable")}>
            <button
              type="button"
              aria-label={t("toolbar.updateAvailable")}
              onClick={onOpenUpdates}
              className="relative flex size-7 shrink-0 items-center justify-center rounded-sm text-[#107C41] hover:bg-accent/60"
            >
              <Download className="size-3.5" />
              <span className="absolute top-0.5 right-0.5 size-1.5 rounded-full bg-[#107C41]" />
            </button>
          </Hint>
        )}
        <Hint label={t("settings.title")}>
          <button
            type="button"
            aria-label={t("settings.title")}
            onClick={onOpenSettings}
            className="flex size-7 shrink-0 items-center justify-center rounded-sm text-muted-foreground hover:bg-accent/60 hover:text-foreground"
          >
            <Settings className="size-3.5 opacity-60" />
          </button>
        </Hint>
      </div>
    </aside>
  );
}
