import type { ReactNode } from "react";

import type { ShapeArrow, ShapeStroke } from "@/lib/data/excel";

/**
 * Arrowhead sizes, as multiples of the line's width. Excel takes them from the
 * file's own `w` and `len` (sm, med, lg) scaled by the stroke, so a hairline
 * would otherwise get an invisible head — hence the floors, which are what the
 * reference diagrams show for their 0.5pt arrows.
 */
const ARROW_LENGTH = { sm: 4, med: 6, lg: 8 } as const;
const ARROW_WIDTH = { sm: 2, med: 3, lg: 4 } as const;

export function arrowSize(arrow: ShapeArrow, lineWidth: number) {
  return {
    length: Math.max(5, (ARROW_LENGTH[arrow.length] ?? 6) * lineWidth),
    half: Math.max(2.5, (ARROW_WIDTH[arrow.width] ?? 3) * lineWidth),
  };
}

/** Where along the marker the line's end should land. */
export function arrowTip(arrow: ShapeArrow, length: number): number {
  // An oval head is a dot sitting *on* the end, not a tip pointing at it.
  return arrow.kind === "oval" ? length / 2 : length;
}

/**
 * A marker per distinct arrowhead. The id has to be readable from both the
 * `defs` that defines it and the shape that points at it, so it is built from
 * what the arrow looks like rather than from a counter.
 */
export function arrowId(prefix: string, arrow: ShapeArrow, line: ShapeStroke): string {
  const color = line.color.replace(/[^0-9a-f]/gi, "");
  return `${prefix}-a-${arrow.kind}-${arrow.width}-${arrow.length}-${color}-${Math.round(line.width * 100)}`;
}

/** A marker's outline in its own box, tip at the right edge. */
export function arrowShape(arrow: ShapeArrow, length: number, half: number): ReactNode {
  const height = half * 2;
  switch (arrow.kind) {
    case "oval":
      return <ellipse cx={length / 2} cy={half} rx={half} ry={half} />;
    case "diamond":
      return (
        <path d={`M 0 ${half} L ${length / 2} 0 L ${length} ${half} L ${length / 2} ${height} Z`} />
      );
    case "stealth":
      return <path d={`M 0 0 L ${length} ${half} L 0 ${height} L ${length * 0.6} ${half} Z`} />;
    case "arrow":
      // An open head, drawn as a stroke rather than a filled area.
      return (
        <path
          d={`M 0 0 L ${length} ${half} L 0 ${height}`}
          fill="none"
          stroke="currentColor"
          strokeWidth={Math.max(1, half / 3)}
        />
      );
    default:
      return <path d={`M 0 0 L ${length} ${half} L 0 ${height} Z`} />;
  }
}
