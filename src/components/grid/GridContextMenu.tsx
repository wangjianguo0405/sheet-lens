import { Copy, Eye, EyeOff, Hash, List, MessageSquareText, Search } from "lucide-react";
import { useTranslation } from "react-i18next";

import { Accelerated, acceleratorOf, pickByAccelerator } from "@/components/shared/Accelerated";
import {
  ContextMenuContent,
  ContextMenuItem,
  ContextMenuSeparator,
} from "@/components/ui/context-menu";
import type { DataValidation, NoteCell } from "@/lib/data/excel";

export interface GridContextMenuProps {
  /** The heading the menu was opened on, or null when it was a cell. */
  menuTarget: { kind: "row" | "col"; index: number } | null;
  /** The note on the cell the menu is about, when it has one. */
  menuNote: NoteCell | null;
  /** The list validation that cell carries, when it has one. */
  menuDropdown: DataValidation | null;
  /** The cell's value, for "search for this". */
  menuText: string;
  /** Whether that cell's note is already on screen. */
  menuNoteShowing: boolean;
  onCopy: () => void;
  onCopyReference: () => void;
  onToggleNote: () => void;
  onPickFromList: () => void;
  onSearchValue: () => void;
  onHideHeader: (hidden: boolean) => void;
}

/**
 * The sheet's right-click menu. A press on a cell acts on the cell; one on a
 * heading acts on the run the selection reaches, which is why the two halves
 * are different sets.
 */
export function GridContextMenu({
  menuTarget,
  menuNote,
  menuDropdown,
  menuText,
  menuNoteShowing,
  onCopy,
  onCopyReference,
  onToggleNote,
  onPickFromList,
  onSearchValue,
  onHideHeader,
}: GridContextMenuProps) {
  const { t } = useTranslation();
  const noteLabel = t(menuNoteShowing ? "grid.hideNote" : "grid.showNote");

  return (
    <ContextMenuContent data-cell-menu className="min-w-[13.5rem]" onKeyDown={pickByAccelerator}>
      <ContextMenuItem
        data-accelerator={acceleratorOf(t("grid.copy"))}
        icon={<Copy />}
        onSelect={onCopy}
      >
        <Accelerated label={t("grid.copy")} />
      </ContextMenuItem>
      {!menuTarget && (
        <>
          <ContextMenuItem
            data-accelerator={acceleratorOf(t("grid.copyReference"))}
            icon={<Hash />}
            onSelect={onCopyReference}
          >
            <Accelerated label={t("grid.copyReference")} />
          </ContextMenuItem>
          {(menuNote || menuDropdown || menuText !== "") && <ContextMenuSeparator />}
          {menuNote && (
            <ContextMenuItem
              data-accelerator={acceleratorOf(noteLabel)}
              icon={<MessageSquareText />}
              onSelect={onToggleNote}
            >
              <Accelerated label={noteLabel} />
            </ContextMenuItem>
          )}
          {menuDropdown && (
            <ContextMenuItem
              data-accelerator={acceleratorOf(t("grid.pickFromList"))}
              icon={<List />}
              onSelect={onPickFromList}
            >
              <Accelerated label={t("grid.pickFromList")} />
            </ContextMenuItem>
          )}
          {menuText !== "" && (
            <ContextMenuItem
              data-accelerator={acceleratorOf(t("grid.searchValue"))}
              icon={<Search />}
              onSelect={onSearchValue}
            >
              <Accelerated label={t("grid.searchValue")} />
            </ContextMenuItem>
          )}
        </>
      )}
      {menuTarget && (
        <>
          <ContextMenuSeparator />
          <ContextMenuItem
            data-accelerator={acceleratorOf(t("grid.hide"))}
            icon={<EyeOff />}
            onSelect={() => onHideHeader(true)}
          >
            <Accelerated label={t("grid.hide")} />
          </ContextMenuItem>
          <ContextMenuItem
            data-accelerator={acceleratorOf(t("grid.unhide"))}
            icon={<Eye />}
            onSelect={() => onHideHeader(false)}
          >
            <Accelerated label={t("grid.unhide")} />
          </ContextMenuItem>
        </>
      )}
    </ContextMenuContent>
  );
}
