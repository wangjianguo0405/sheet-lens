import type { Point } from "@/lib/core/geometry";
import { SPLIT_BAR } from "@/lib/core/gridSplit";

export interface SplitGripsProps {
  geometry: Point;
  headerW: number;
  headerH: number;
  /** The grid's zoom as a percentage, as the grip's place is on screen. */
  zoom: number;
  /** Starts dragging the line on `axis`. */
  onDrag: (axis: "x" | "y") => void;
}

/**
 * The split lines themselves: a thin grip on each, which is how Excel lets a
 * split be moved after it is made.
 */
export function SplitGrips({ geometry, headerW, headerH, zoom, onDrag }: SplitGripsProps) {
  return (
    <>
      {geometry.x > headerW && (
        <div
          onPointerDown={(event) => {
            event.preventDefault();
            event.stopPropagation();
            onDrag("x");
          }}
          className="absolute top-0 z-10"
          style={{
            left: (geometry.x + SPLIT_BAR / 2) * (zoom / 100) - 5,
            width: 10,
            height: "100%",
            cursor: "col-resize",
          }}
        />
      )}
      {geometry.y > headerH && (
        <div
          onPointerDown={(event) => {
            event.preventDefault();
            event.stopPropagation();
            onDrag("y");
          }}
          className="absolute left-0 z-10"
          style={{
            top: (geometry.y + SPLIT_BAR / 2) * (zoom / 100) - 5,
            height: 10,
            width: "100%",
            cursor: "row-resize",
          }}
        />
      )}
    </>
  );
}
