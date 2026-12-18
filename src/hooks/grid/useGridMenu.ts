import { useRef, useState } from "react";

import type { MenuTarget } from "@/components/grid/CanvasGridProps";
import { cellKey } from "@/lib/core/gridMetrics";
import type { CellPos, DataValidation, NoteCell } from "@/lib/data/excel";
import { selectionAnchor, type Selection } from "@/lib/model/selection";
import type { SheetLookups } from "@/hooks/grid/gridShared";

interface GridMenuOptions {
  selection: Selection;
  /** The notes by cell, as the paint and the hover box read them. */
  notesByCell: Map<number, NoteCell>;
  sheetCols: number;
  /** The list rule the cursor sits on, when it is one a dropdown can be opened on. */
  dropdownRuleAt: (row: number, col: number) => DataValidation | null;
  lookups: Pick<SheetLookups, "cellAt">;
  previewNote?: CellPos | null;
}

/**
 * The context menu's target and what the menu offers for the active cell:
 * its note and validation, and the text the search item would use.
 */
export function useGridMenu({
  selection,
  notesByCell,
  sheetCols,
  dropdownRuleAt,
  lookups: { cellAt },
  previewNote,
}: GridMenuOptions) {
  /**
   * The header the context menu was opened on, when it was one.
   *
   * Kept in a ref beside the state: the state is what the menu draws from, but
   * the action must read the target the pointer chose, not whichever render the
   * item's handler closed over — and a target that outlived its menu sent the
   * next command wherever the last right-click had been.
   */
  const [menuTarget, setMenuTarget] = useState<MenuTarget>(null);
  const menuTargetRef = useRef<MenuTarget>(null);

  const aimMenuAt = (target: MenuTarget) => {
    menuTargetRef.current = target;
    setMenuTarget(target);
  };

  /**
   * What the cell's menu offers: the active cell (a right-click inside a block
   * leaves the block, so this is the cell its commands act on), its note and
   * validation, and the text the search item would use.
   */
  const menuCell = selectionAnchor(selection);
  const menuNote = notesByCell.get(cellKey(sheetCols, menuCell.row, menuCell.col)) ?? null;
  const menuDropdown = dropdownRuleAt(menuCell.row, menuCell.col);
  const menuText = cellAt(menuCell.row, menuCell.col)?.text ?? "";
  const menuNoteShowing = previewNote?.row === menuCell.row && previewNote?.col === menuCell.col;

  return {
    menuTarget,
    menuTargetRef,
    aimMenuAt,
    menuCell,
    menuNote,
    menuDropdown,
    menuText,
    menuNoteShowing,
  };
}
