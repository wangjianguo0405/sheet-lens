import type { TFunction } from "i18next";
import { AppWindow } from "lucide-react";
import { openPath } from "@tauri-apps/plugin-opener";
import { toast } from "sonner";

import {
  ContextMenuItem,
  ContextMenuSeparator,
  ContextMenuSub,
  ContextMenuSubContent,
  ContextMenuSubTrigger,
} from "@/components/ui/context-menu";
import { useOpeners } from "@/hooks/app/useOpeners";
import { openWith } from "@/lib/data/openers";

export interface OpenWithMenuProps {
  t: TFunction;
  path: string;
  /** The submenu's own wording, which the two menus spell differently. */
  trigger: string;
  /** The system default's wording. */
  defaultLabel: string;
  /** The menus' text size, as their own items carry it. */
  className?: string;
  icon?: React.ReactNode;
}

/**
 * The "open with" submenu a workbook's menu carries: the programs this machine
 * registered for the file's type, then the system default that was there
 * before them — a viewer's workbook is often wanted in the editor that owns
 * the format, and the default association may well be this viewer itself.
 *
 * A named program is started with the path as its first argument, which every
 * spreadsheet application takes, rather than through the default association.
 */
export function OpenWithMenu({
  t,
  path,
  trigger,
  defaultLabel,
  className,
  icon = <AppWindow />,
}: OpenWithMenuProps) {
  const openers = useOpeners(path);
  return (
    <ContextMenuSub>
      <ContextMenuSubTrigger className={className} icon={icon}>
        {trigger}
      </ContextMenuSubTrigger>
      <ContextMenuSubContent className="min-w-40">
        {openers.map((opener) => (
          <ContextMenuItem
            key={opener.exe}
            className={className}
            onSelect={() =>
              void openWith(path, opener.exe).catch(() => toast.error(t("toast.openFailed")))
            }
          >
            {opener.name}
          </ContextMenuItem>
        ))}
        {openers.length > 0 && <ContextMenuSeparator />}
        <ContextMenuItem
          className={className}
          onSelect={() => {
            // The harness has no desktop behind it; a view must not fail
            // because of where it was opened.
            void openPath(path).catch(() => toast.error(t("toast.openFailed")));
          }}
        >
          {defaultLabel}
        </ContextMenuItem>
      </ContextMenuSubContent>
    </ContextMenuSub>
  );
}
