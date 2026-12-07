import type { RefObject } from "react";

import type { Point } from "@/lib/core/geometry";

export interface ValueListProps {
  list: { items: string[] } & Point;
  listRef: RefObject<HTMLDivElement | null>;
  onClose: () => void;
}

/**
 * The values a list validation allows, under its own arrow. Choosing one
 * closes the box: this is a viewer, so nothing is written back.
 */
export function ValueList({ list, listRef, onClose }: ValueListProps) {
  return (
    <div
      ref={listRef}
      role="listbox"
      tabIndex={-1}
      aria-orientation="vertical"
      className="fixed z-50 max-h-64 min-w-48 overflow-auto border border-border bg-background py-1 text-xs shadow-md outline-none"
      style={{ left: list.x, top: list.y }}
    >
      {list.items.map((item, index) => (
        <div
          key={`${index}-${item}`}
          role="option"
          aria-selected={false}
          className="cursor-default truncate px-2 py-1 data-[active=true]:bg-accent hover:bg-accent"
          onPointerDown={(event) => event.stopPropagation()}
          onClick={onClose}
        >
          {item}
        </div>
      ))}
    </div>
  );
}
