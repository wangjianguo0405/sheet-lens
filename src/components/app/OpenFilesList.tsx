import { Check, ChevronDown, X } from "lucide-react";
import type { MouseEvent as ReactMouseEvent, RefObject } from "react";
import type { TFunction } from "i18next";

import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Hint } from "@/components/shared/Hint";
import type { FileTab } from "@/components/app/FileTabsShared";

export interface OpenFilesListProps {
  t: TFunction;
  tabs: FileTab[];
  active: string | null;
  homeOpen: boolean;
  atHome: boolean;
  onSelect: (path: string) => void;
  onClose: (path: string) => void;
  onHome: () => void;
  onCloseHome: () => void;
  /** The ▼ itself, measured so it is not counted as room the tabs have. */
  triggerRef: RefObject<HTMLButtonElement | null>;
}

/**
 * What is open, listed. The tabs that no longer fit are still open files, and
 * this is how one is reached without walking the strip to the end — Chrome and
 * Firefox keep the same chevron at the end of their tab strips, and it appears
 * on the same condition: the moment the tabs stop fitting. It stands beside the
 * strip rather than over it, so nothing scrolls under it and no tab is ever
 * half behind it.
 */
export function OpenFilesList({
  t,
  tabs,
  active,
  homeOpen,
  atHome,
  onSelect,
  onClose,
  onHome,
  onCloseHome,
  triggerRef,
}: OpenFilesListProps) {
  return (
    <DropdownMenu>
      <Hint label={t("tabs.list")}>
        <DropdownMenuTrigger asChild>
          <button
            ref={triggerRef}
            type="button"
            aria-label={t("tabs.list")}
            className="flex shrink-0 items-center border-l border-border px-2 text-muted-foreground hover:bg-accent/40 hover:text-foreground"
          >
            <ChevronDown className="size-3.5" />
          </button>
        </DropdownMenuTrigger>
      </Hint>
      <DropdownMenuContent align="end" className="min-w-56">
        <DropdownMenuLabel className="text-[10px]">{t("tabs.list")}</DropdownMenuLabel>
        {tabs.map((tab) => (
          <Row
            key={tab.path}
            label={tab.fileName}
            title={tab.path}
            current={tab.path === active}
            onSelect={() => onSelect(tab.path)}
            onClose={() => onClose(tab.path)}
            closeLabel={t("tabs.close", { name: tab.fileName })}
          />
        ))}
        {homeOpen && (
          <Row
            label={t("tabs.new")}
            current={atHome}
            onSelect={onHome}
            onClose={onCloseHome}
            closeLabel={t("tabs.close", { name: t("tabs.new") })}
          />
        )}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

/**
 * One line of the open-files list: what it is, whether it is the one showing,
 * and a way to close it.
 *
 * The × is a button inside the item, so its press has to be kept from reaching
 * the item — otherwise closing a file would also switch to it and shut the list,
 * which is the opposite of what a list you are tidying up should do.
 */
function Row({
  label,
  title,
  current,
  onSelect,
  onClose,
  closeLabel,
}: {
  label: string;
  title?: string;
  current: boolean;
  onSelect: () => void;
  onClose: () => void;
  closeLabel: string;
}) {
  const keep = (event: ReactMouseEvent) => event.stopPropagation();
  return (
    <DropdownMenuItem
      className="text-xs"
      // The tick sits in the icon column, which is held open for every line
      // whether or not it is the one showing.
      icon={current ? <Check /> : null}
      onSelect={onSelect}
    >
      <span className="min-w-0 flex-1 truncate" title={title ?? label}>
        {label}
      </span>
      <Hint label={closeLabel}>
        <button
          type="button"
          aria-label={closeLabel}
          onPointerDown={keep}
          onPointerUp={keep}
          onClick={(event) => {
            keep(event);
            onClose();
          }}
          className="shrink-0 rounded-sm p-0.5 text-muted-foreground hover:bg-accent hover:text-foreground"
        >
          <X className="size-3" />
        </button>
      </Hint>
    </DropdownMenuItem>
  );
}
