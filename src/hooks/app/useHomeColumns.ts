import {
  useEffect,
  useRef,
  useState,
  type CSSProperties,
  type PointerEvent as ReactPointerEvent,
} from "react";

import {
  HOME_COLUMN_MAX,
  HOME_COLUMN_MIN,
  readHomeColumns,
  storeHomeColumns,
  type HomeColumns,
} from "@/lib/ui/homeColumns";

/** The start page's table column widths, dragged at the header and kept between runs. */
export function useHomeColumns() {
  const [widths, setWidths] = useState(readHomeColumns);
  const [draggingColumn, setDraggingColumn] = useState<keyof HomeColumns | null>(null);
  const dragStart = useRef<{ x: number; width: number } | null>(null);

  useEffect(() => {
    storeHomeColumns(widths);
  }, [widths]);

  useEffect(() => {
    if (!draggingColumn) return;
    const move = (event: PointerEvent) => {
      const start = dragStart.current;
      if (!start) return;
      const width = Math.min(
        HOME_COLUMN_MAX,
        Math.max(HOME_COLUMN_MIN[draggingColumn], start.width + event.clientX - start.x),
      );
      setWidths((current) => ({ ...current, [draggingColumn]: width }));
    };
    const stop = () => setDraggingColumn(null);
    const { cursor, userSelect } = document.body.style;
    document.body.style.cursor = "col-resize";
    document.body.style.userSelect = "none";
    window.addEventListener("pointermove", move);
    window.addEventListener("pointerup", stop);
    window.addEventListener("pointercancel", stop);
    return () => {
      document.body.style.cursor = cursor;
      document.body.style.userSelect = userSelect;
      window.removeEventListener("pointermove", move);
      window.removeEventListener("pointerup", stop);
      window.removeEventListener("pointercancel", stop);
    };
  }, [draggingColumn]);

  const startColumnDrag = (column: keyof HomeColumns, event: ReactPointerEvent<HTMLDivElement>) => {
    event.preventDefault();
    dragStart.current = { x: event.clientX, width: widths[column] };
    setDraggingColumn(column);
  };

  const gridStyle: CSSProperties = {
    gridTemplateColumns: `${widths.name}px ${widths.location}px ${widths.modified}px ${widths.size}px minmax(3.5rem, 1fr)`,
  };

  return { gridStyle, startColumnDrag };
}
