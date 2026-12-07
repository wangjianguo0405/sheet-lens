import type { RefObject } from "react";
import type { TFunction } from "i18next";

import { Hint } from "@/components/shared/Hint";
import type { SheetInfo } from "@/lib/data/excel";
import { cn } from "@/lib/ui/utils";
import { activeWash, readableOn, type TabDrag } from "@/components/app/SheetTabsShared";

export interface SheetTabProps {
  t: TFunction;
  sheet: SheetInfo;
  index: number;
  active: string;
  selected: Set<string>;
  colors: Map<string, string>;
  /** The tab whose name is open over it, or null. */
  editing: string | null;
  editorRef: RefObject<HTMLDivElement | null>;
  /** The tab being carried, for its dragged look. */
  dragged: string | null;
  /** Where a press on a tab is held, until it moves and becomes a drag. */
  dragRef: RefObject<TabDrag | null>;
  onTabClick: (name: string, mods: { ctrl: boolean; shift: boolean }) => void;
  onEditing: (name: string) => void;
  onMenu: (at: { sheet: string; x: number; y: number }) => void;
}

/**
 * One sheet's tab: its name, its colour, and the field a double-click opens
 * over it.
 *
 * The name opens as a cell's text does — one to read and copy from, not to
 * change, since a sheet's name belongs to the file. The field is a ring rather
 * than a border: the strip's tabs are laid out edge to edge, and a border would
 * widen this one and shift every tab after it the moment it opened.
 */
export function SheetTab({
  t,
  sheet,
  index,
  active,
  selected,
  colors,
  editing,
  editorRef,
  dragged,
  dragRef,
  onTabClick,
  onEditing,
  onMenu,
}: SheetTabProps) {
  const isActive = sheet.name === active;
  const isSelected = selected.has(sheet.name);
  const title = t("sheets.tabTitle", {
    name: sheet.name,
    rows: sheet.rows,
    cols: sheet.cols,
  });
  // The reader's colour over the workbook's, which is what the tab is drawn in
  // and what the palette below rings.
  const color = colors.get(sheet.name) ?? sheet.tabColor ?? null;
  const className = cn(
    "shrink-0 border-r border-b-2 border-border px-3 py-1 text-xs whitespace-nowrap transition select-none",
    isActive
      ? "border-b-[#107C41] bg-background font-medium text-foreground"
      : isSelected
        ? // Grouped with the active sheet: Excel keeps them looking
          // selected, without the raised face the current one has.
          "border-b-[#107C41]/40 bg-background text-foreground"
        : "border-b-transparent text-muted-foreground hover:bg-accent/40 hover:text-foreground",
    // A tab filled with its own colour has the grey the others take on hover
    // sitting behind an inline fill that wins, so it lightens instead — the
    // same "this one is under the pointer".
    !isActive && color && "hover:brightness-110",
    dragged === sheet.name && "cursor-grabbing opacity-70",
  );
  // A tab that has a colour is filled with it, name and all — Excel paints the
  // whole tab, not a strip along its foot. The current sheet keeps the raised
  // tab instead, washed with that same colour, so it still says which sheet it
  // is without going solid like the others.
  const style = color
    ? isActive
      ? { backgroundImage: activeWash(color) }
      : {
          backgroundColor: color,
          color: readableOn(color),
        }
    : undefined;

  if (sheet.name === editing) {
    return (
      <div
        key={sheet.name}
        ref={editorRef}
        data-sheet={sheet.name}
        title={title}
        contentEditable
        suppressContentEditableWarning
        spellCheck={false}
        onPaste={(event) => event.preventDefault()}
        onDrop={(event) => event.preventDefault()}
        className={cn(
          className,
          "cursor-text outline-none select-text ring-1 ring-ring ring-inset",
        )}
        style={style}
      >
        {sheet.name}
      </div>
    );
  }

  return (
    <Hint label={title}>
      <button
        type="button"
        data-sheet={sheet.name}
        onPointerDown={(event) => {
          if (event.button !== 0) return;
          dragRef.current = {
            name: sheet.name,
            from: index,
            x: event.clientX,
            last: event.clientX,
            moved: false,
            gap: null,
          };
        }}
        onClick={(event) =>
          onTabClick(sheet.name, {
            ctrl: event.ctrlKey || event.metaKey,
            shift: event.shiftKey,
          })
        }
        // The second press is the one that opens the name, and the first has
        // selected the sheet by then — which is what Excel does with a tab that
        // is not the current one.
        onDoubleClick={() => onEditing(sheet.name)}
        // The colour menu, opened from where the press was rather than from
        // the tab's own box: see the strip's menu in SheetTabsMenus.
        onContextMenu={(event) => {
          event.preventDefault();
          onMenu({ sheet: sheet.name, x: event.clientX, y: event.clientY });
        }}
        className={className}
        style={style}
      >
        {sheet.name}
      </button>
    </Hint>
  );
}
