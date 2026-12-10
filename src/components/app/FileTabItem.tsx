import {
  Copy,
  FileSpreadsheet,
  FolderOpen,
  PanelLeftClose,
  PanelRightClose,
  RotateCw,
  SquareArrowOutUpRight,
  X,
  XCircle,
  XSquare,
} from "lucide-react";
import type { TFunction } from "i18next";
import { revealItemInDir } from "@tauri-apps/plugin-opener";
import { toast } from "sonner";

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
import { Hint } from "@/components/shared/Hint";
import { OpenWithMenu } from "@/components/shared/OpenWithMenu";
import { Accelerated, acceleratorOf, pickByAccelerator } from "@/components/shared/Accelerated";
import { copyText } from "@/lib/ui/clipboard";
import { relativeUnderRoots } from "@/lib/data/fileTree";
import { cn } from "@/lib/ui/utils";
import { middleClose, type FileTab } from "@/components/app/FileTabsShared";

export interface FileTabItemProps {
  t: TFunction;
  tab: FileTab;
  index: number;
  active: string | null;
  /** The tab being carried, for its dragged look. */
  dragged: string | null;
  tabs: FileTab[];
  /** The folder tree's roots, for the relative path a tab can offer. */
  roots: string[];
  holdTab: (event: React.PointerEvent, path: string, index: number) => void;
  onSelect: (path: string) => void;
  onClose: (path: string) => void;
  onCloseMany: (paths: string[], activate?: string) => void;
  onReload: (path: string) => void;
  moveToNewWindow: (path: string) => void;
}

/**
 * One workbook's tab in the strip, with the menu its right-click opens.
 *
 * The menu follows the one order every context menu in the app keeps: what the
 * entry itself does, then what the system opens it with, then its name and
 * paths — what is worth having somewhere else, a bug report or a chat message —
 * then where it sits on disk. Reading a tab again is for the workbook that
 * changed underneath us, which Excel being open on it is the usual cause of; a
 * window of its own is the other thing a tab can do, and the tab goes with it.
 */
export function FileTabItem({
  t,
  tab,
  index,
  active,
  dragged,
  tabs,
  roots,
  holdTab,
  onSelect,
  onClose,
  onCloseMany,
  onReload,
  moveToNewWindow,
}: FileTabItemProps) {
  const isActive = tab.path === active;
  const others = tabs.filter((one) => one.path !== tab.path);
  const left = tabs.slice(0, index);
  const right = tabs.slice(index + 1);
  const relative = relativeUnderRoots(roots, tab.path);
  return (
    <ContextMenu>
      <ContextMenuTrigger asChild>
        <div
          data-file-tab={tab.path}
          onPointerDown={(event) => holdTab(event, tab.path, index)}
          // The whole tab is the target, not just the name inside it: the
          // padding, the room the × leaves, and the rule under the tab are all
          // part of the tab as it reads on screen, and a press on any of them
          // means this tab.
          onClick={() => onSelect(tab.path)}
          className={cn(
            "group relative mt-1.5 flex max-w-64 shrink-0 cursor-grab items-center gap-1.5 rounded-t-[10px] border-b-2 px-3 py-1 text-xs select-none",
            isActive
              ? "border-b-[#107C41] bg-background font-medium text-foreground"
              : "border-b-transparent text-muted-foreground hover:bg-accent/40 hover:text-foreground",
            dragged === tab.path && "cursor-grabbing opacity-70",
          )}
          onAuxClick={middleClose(() => onClose(tab.path))}
        >
          {/* The concave feet Chrome rounds into an active tab's footing: a
              10px square in the strip's tint with a 10px quarter circle of the
              tab's own white cut into its top corner. */}
          {isActive && (
            <>
              <span
                aria-hidden
                className="pointer-events-none absolute -bottom-0.5 -left-2.5 size-2.5 bg-[radial-gradient(circle_at_0_0,transparent_9.5px,var(--background)_10px)] dark:hidden"
              />
              <span
                aria-hidden
                className="pointer-events-none absolute -right-2.5 -bottom-0.5 size-2.5 bg-[radial-gradient(circle_at_100%_0,transparent_9.5px,var(--background)_10px)] dark:hidden"
              />
            </>
          )}
          {/* The mark the file lists already use, so a tab and its row read as
              the same workbook. */}
          <FileSpreadsheet className="size-3.5 shrink-0 text-[#107C41]" />
          <Hint label={tab.path}>
            <button type="button" className="cursor-grab truncate">
              {tab.fileName}
            </button>
          </Hint>
          <button
            type="button"
            data-tab-close
            aria-label={t("tabs.close", { name: tab.fileName })}
            className={cn(
              "rounded-full p-0.5 transition-opacity hover:bg-accent",
              isActive ? "opacity-60" : "opacity-35 group-hover:opacity-70",
            )}
            onClick={(event) => {
              // The tab under it would otherwise take the press as a click of
              // its own and switch to the tab being closed.
              event.stopPropagation();
              onClose(tab.path);
            }}
          >
            <X className="size-3" />
          </button>
        </div>
      </ContextMenuTrigger>
      <ContextMenuContent className="min-w-44" onKeyDown={pickByAccelerator}>
        <ContextMenuItem
          className="text-xs"
          data-accelerator={acceleratorOf(t("tabs.reload"))}
          icon={<RotateCw />}
          onSelect={() => onReload(tab.path)}
        >
          <Accelerated label={t("tabs.reload")} />
        </ContextMenuItem>
        <ContextMenuItem
          className="text-xs"
          icon={<SquareArrowOutUpRight />}
          onSelect={() => moveToNewWindow(tab.path)}
        >
          {t("tabs.openInNewWindow")}
        </ContextMenuItem>
        <ContextMenuSeparator />
        <OpenWithMenu
          t={t}
          path={tab.path}
          trigger={t("tabs.openWith")}
          defaultLabel={t("tabs.openDefault")}
          className="text-xs"
        />
        <ContextMenuSub>
          <ContextMenuSubTrigger className="text-xs" icon={<Copy />}>
            {t("tabs.copy")}
          </ContextMenuSubTrigger>
          <ContextMenuSubContent>
            <ContextMenuItem
              className="text-xs"
              onSelect={() => {
                void copyText(tab.fileName).then((ok) =>
                  ok ? toast.success(t("toast.copied")) : toast.error(t("toast.copyFailed")),
                );
              }}
            >
              {t("tabs.copyName")}
            </ContextMenuItem>
            <ContextMenuItem
              className="text-xs"
              onSelect={() => {
                void copyText(tab.path).then((ok) =>
                  ok ? toast.success(t("toast.copied")) : toast.error(t("toast.copyFailed")),
                );
              }}
            >
              {t("tabs.copyPath")}
            </ContextMenuItem>
            {/* Only below one of the tree's roots: nowhere else is there a
                shorter name than the absolute one above. */}
            {relative !== null && (
              <ContextMenuItem
                className="text-xs"
                onSelect={() => {
                  void copyText(relative).then((ok) =>
                    ok ? toast.success(t("toast.copied")) : toast.error(t("toast.copyFailed")),
                  );
                }}
              >
                {t("tabs.copyRelativePath")}
              </ContextMenuItem>
            )}
          </ContextMenuSubContent>
        </ContextMenuSub>
        <ContextMenuItem
          className="text-xs"
          icon={<FolderOpen />}
          onSelect={() => {
            // The harness has no file manager behind it; a view must not fail
            // because of where it was opened.
            void revealItemInDir(tab.path).catch(() => toast.error(t("toast.openFailed")));
          }}
        >
          {t("tabs.reveal")}
        </ContextMenuItem>
        <ContextMenuSeparator />
        {/* Closing, last and together: the one under the pointer, then the
            sweep options — greyed out when there is nothing for them to take
            away — and "close all" behind its own rule, since it is the one
            command here with no undo behind it. A viewer's menu is opened to
            get at the path or to read the file again far more often than to
            shut it. */}
        <ContextMenuItem
          className="text-xs"
          data-accelerator={acceleratorOf(t("tabs.closeThis"))}
          icon={<X />}
          onSelect={() => onClose(tab.path)}
        >
          <Accelerated label={t("tabs.closeThis")} />
        </ContextMenuItem>
        <ContextMenuItem
          className="text-xs"
          icon={<XSquare />}
          disabled={others.length === 0}
          onSelect={() =>
            onCloseMany(
              others.map((one) => one.path),
              tab.path,
            )
          }
        >
          {t("tabs.closeOthers")}
        </ContextMenuItem>
        <ContextMenuItem
          className="text-xs"
          icon={<PanelLeftClose />}
          disabled={left.length === 0}
          onSelect={() =>
            onCloseMany(
              left.map((one) => one.path),
              tab.path,
            )
          }
        >
          {t("tabs.closeLeft")}
        </ContextMenuItem>
        <ContextMenuItem
          className="text-xs"
          icon={<PanelRightClose />}
          disabled={right.length === 0}
          onSelect={() =>
            onCloseMany(
              right.map((one) => one.path),
              tab.path,
            )
          }
        >
          {t("tabs.closeRight")}
        </ContextMenuItem>
        <ContextMenuSeparator />
        <ContextMenuItem
          className="text-xs"
          icon={<XCircle />}
          onSelect={() => onCloseMany(tabs.map((one) => one.path))}
        >
          {t("tabs.closeAll")}
        </ContextMenuItem>
      </ContextMenuContent>
    </ContextMenu>
  );
}
