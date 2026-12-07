import type { RefObject } from "react";
import { Copy, Eye, EyeOff, Search, X } from "lucide-react";
import type { TFunction } from "i18next";
import { toast } from "sonner";

import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuRadioGroup,
  DropdownMenuRadioItem,
  DropdownMenuSeparator,
  DropdownMenuSub,
  DropdownMenuSubContent,
  DropdownMenuSubTrigger,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Accelerated, acceleratorOf, pickByAccelerator } from "@/components/shared/Accelerated";
import { ColorPalette } from "@/components/shared/ColorPalette";
import { Input } from "@/components/ui/input";
import type { UnhideAnchor } from "@/components/dialogs/UnhideDialog";
import { copyText } from "@/lib/ui/clipboard";
import type { SheetInfo } from "@/lib/data/excel";
import type { Point } from "@/lib/core/geometry";
import { anchorOf } from "@/components/app/SheetTabsShared";

export interface SheetListMenuProps {
  t: TFunction;
  open: boolean;
  onOpenChange: (open: boolean) => void;
  /** Where the right-click on the arrows stood. */
  anchor: Point | null;
  filter: string;
  onFilter: (value: string) => void;
  inputRef: RefObject<HTMLInputElement | null>;
  /** The sheets the filter leaves. */
  listed: SheetInfo[];
  active: string;
  onSelect: (name: string) => void;
}

/**
 * The sheet list a right-click on the arrows opens, hung off the pointer
 * exactly as the tab's own menu is — and for the same reason: a context menu
 * always opens to the right of whatever it is attached to, and this belongs at
 * the press. It opens *downwards* from the point, so the pointer sits at its
 * top-left corner; at the foot of a window there is nowhere below to go, so it
 * flips up over the sheet.
 *
 * Its first row is a filter. The list is how a sheet is reached without walking
 * the arrows, and a workbook with enough sheets for that is one where typing
 * the name beats reading the list.
 */
export function SheetListMenu({
  t,
  open,
  onOpenChange,
  anchor,
  filter,
  onFilter,
  inputRef,
  listed,
  active,
  onSelect,
}: SheetListMenuProps) {
  return (
    <DropdownMenu open={open} onOpenChange={onOpenChange}>
      <DropdownMenuTrigger asChild>
        <span
          aria-hidden
          className="pointer-events-none fixed size-px"
          style={{ left: anchor?.x ?? 0, top: anchor?.y ?? 0 }}
        />
      </DropdownMenuTrigger>
      <DropdownMenuContent side="bottom" align="start" sideOffset={3} className="max-h-80 min-w-48">
        <DropdownMenuLabel className="text-[10px]">{t("sheets.list")}</DropdownMenuLabel>
        <div className="mx-1 mb-1 flex items-center gap-1.5 border-b border-border px-1 pb-1">
          <Search className="size-3.5 shrink-0 text-muted-foreground" />
          <Input
            ref={inputRef}
            value={filter}
            onChange={(event) => onFilter(event.target.value)}
            onKeyDown={(event) => {
              // A menu reads the keyboard itself — arrows between items, letters
              // as typeahead — so the field keeps those and hands back only the
              // two keys that mean something in a filter.
              event.stopPropagation();
              if (event.key === "Escape") {
                onOpenChange(false);
                onFilter("");
              } else if (event.key === "Enter") {
                const first = listed[0];
                if (!first) return;
                onSelect(first.name);
                onOpenChange(false);
                onFilter("");
              }
            }}
            placeholder={t("sheets.filter")}
            className="h-6 border-0 bg-transparent px-0 text-xs shadow-none select-text focus-visible:ring-0"
          />
          {filter && (
            <button
              type="button"
              aria-label={t("sheets.clearFilter")}
              onClick={() => {
                onFilter("");
                inputRef.current?.focus();
              }}
              className="shrink-0 rounded-sm p-0.5 text-muted-foreground hover:bg-accent"
            >
              <X className="size-3" />
            </button>
          )}
        </div>
        {/* The rows scroll under the filter rather than with it: a field that
            slid out of view at the top of a long list would be no filter. */}
        <DropdownMenuRadioGroup
          value={active}
          onValueChange={onSelect}
          className="max-h-60 overflow-y-auto"
        >
          {listed.map((sheet) => (
            <DropdownMenuRadioItem key={sheet.name} value={sheet.name} className="text-xs">
              <span className="truncate">{sheet.name}</span>
            </DropdownMenuRadioItem>
          ))}
        </DropdownMenuRadioGroup>
        {listed.length === 0 && (
          <p className="px-2 py-3 text-xs text-muted-foreground">{t("sheets.none")}</p>
        )}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

export interface TabColorMenuProps {
  t: TFunction;
  open: boolean;
  onOpenChange: (open: boolean) => void;
  /** The tab the right-click was on, and where on it. */
  anchor: ({ sheet: string } & Point) | null;
  menuRef: RefObject<HTMLDivElement | null>;
  sheets: SheetInfo[];
  hiddenCount: number;
  selected: Set<string>;
  colors: Map<string, string>;
  onUnhide: (at: UnhideAnchor | null) => void;
  onHide: (sheet: string) => void;
  onColor: (sheet: string, color: string | null) => void;
}

/**
 * Excel's right-click on a tab, which for this app holds what a viewer can do
 * with one: hide it, bring hidden ones back, copy its name, colour it. Nothing
 * is written back, so the colour is the reader's own — and it lands on the tab
 * that was pointed at rather than moving the selection, which a right-click on
 * a tab does not do in Excel either.
 *
 * A menu of its own rather than the strip's shared context menu, because a
 * context menu may not choose the side it opens on — Radix anchors one to the
 * pointer and puts it to the right, and this one belongs *above* the pointer,
 * the way Excel opens a tab's menu out over the sheet. So the anchor is a
 * hair's-breadth box placed where the press was, and the menu hangs off that
 * with the corners set here: its bottom-left corner sits just above and to the
 * right of the pointer.
 */
export function TabColorMenu({
  t,
  open,
  onOpenChange,
  anchor,
  menuRef,
  sheets,
  hiddenCount,
  selected,
  colors,
  onUnhide,
  onHide,
  onColor,
}: TabColorMenuProps) {
  return (
    <DropdownMenu open={open} onOpenChange={onOpenChange}>
      <DropdownMenuTrigger asChild>
        <span
          aria-hidden
          className="pointer-events-none fixed size-px"
          // The few pixels to the right are the anchor's own: the menu's left
          // edge lands on it, and an align offset is not something this menu
          // answers to.
          style={{ left: (anchor?.x ?? 0) + 4, top: anchor?.y ?? 0 }}
        />
      </DropdownMenuTrigger>
      <DropdownMenuContent
        ref={menuRef}
        side="top"
        align="start"
        sideOffset={3}
        className="min-w-44"
        onKeyDown={pickByAccelerator}
      >
        {/*
          Excel's two sheet commands, above the colour, and in its order:
          Unhide is greyed until there is something to bring back, and Hide
          until there is a sheet it could take away — hiding the only one
          still on the strip would leave the workbook with nothing to show,
          which Excel refuses outright.
        */}
        <DropdownMenuItem
          data-accelerator={acceleratorOf(t("sheets.unhide"))}
          disabled={hiddenCount === 0}
          icon={<Eye />}
          onSelect={() => onUnhide(anchorOf(menuRef.current))}
          className="text-xs"
        >
          <Accelerated label={t("sheets.unhide")} />
        </DropdownMenuItem>
        <DropdownMenuItem
          data-accelerator={acceleratorOf(t("sheets.hide"))}
          // Hiding everything on the strip would leave nothing to show, so
          // that is exactly when the command greys out.
          disabled={sheets.length <= (anchor && selected.has(anchor.sheet) ? selected.size : 1)}
          icon={<EyeOff />}
          onSelect={() => {
            if (anchor !== null) onHide(anchor.sheet);
          }}
          className="text-xs"
        >
          <Accelerated label={t("sheets.hide")} />
        </DropdownMenuItem>
        <DropdownMenuSeparator />
        {/*
          The name belongs to the file and is the one thing on a tab worth
          having somewhere else — a bug report, a chat message — so it goes
          to the clipboard as it stands, the right-clicked tab's wherever
          that tab is in the strip.
        */}
        <DropdownMenuItem
          data-accelerator={acceleratorOf(t("sheets.copyName"))}
          icon={<Copy />}
          onSelect={() => {
            if (anchor === null) return;
            void copyText(anchor.sheet).then((ok) =>
              ok ? toast.success(t("toast.copied")) : toast.error(t("toast.copyFailed")),
            );
          }}
          className="text-xs"
        >
          <Accelerated label={t("sheets.copyName")} />
        </DropdownMenuItem>
        <DropdownMenuSub>
          <DropdownMenuSubTrigger className="text-xs">
            {t("sheets.tabColor")}
          </DropdownMenuSubTrigger>
          <DropdownMenuSubContent>
            <ColorPalette
              variant="dropdown"
              current={
                anchor === null
                  ? null
                  : (colors.get(anchor.sheet) ??
                    sheets.find((one) => one.name === anchor.sheet)?.tabColor ??
                    null)
              }
              clearLabel={t("sheets.tabColorNone")}
              onPick={(fill) => {
                if (anchor !== null) onColor(anchor.sheet, fill);
              }}
            />
          </DropdownMenuSubContent>
        </DropdownMenuSub>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}
