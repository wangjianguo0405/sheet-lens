import type { NoteCell } from "@/lib/data/excel";
import type { Point } from "@/lib/core/geometry";
import { CJK_FALLBACK } from "@/lib/core/gridMetrics";

export interface NoteTipProps {
  tip: {
    x: number;
    y: number;
    w: number;
    h: number;
    /** The leader line: the box's corner it starts at, and the cell's it points to. */
    from: Point;
    to: Point;
    note: NoteCell;
  };
  zoom: number;
  fontFamily: string | null;
}

/**
 * Excel's leader from the note box to its cell, and the box itself. The box
 * keeps the file's width but grows downward when the text needs more room than
 * the file's box gives it (Excel's own line spacing is 1.25, tighter than a
 * browser's default, and its text runs to the very edge).
 */
export function NoteTip({ tip, zoom, fontFamily }: NoteTipProps) {
  const { from, to } = tip;
  const dx = to.x - from.x;
  const dy = to.y - from.y;
  const length = Math.hypot(dx, dy) || 1;
  const ux = dx / length;
  const uy = dy / length;
  // The head is six pixels long and three wide either side, in screen pixels:
  // Excel keeps the leader at 1px however far the sheet zooms.
  const baseX = to.x - ux * 6;
  const baseY = to.y - uy * 6;

  return (
    <>
      <svg className="pointer-events-none fixed inset-0 z-40 h-full w-full" aria-hidden>
        <line x1={from.x} y1={from.y} x2={baseX} y2={baseY} stroke="#000" strokeWidth={1} />
        <polygon
          points={`${to.x},${to.y} ${baseX - uy * 3},${baseY + ux * 3} ${baseX + uy * 3},${baseY - ux * 3}`}
          fill="#000"
        />
      </svg>
      <div
        className="pointer-events-none fixed z-40 overflow-hidden border border-black bg-[#ffffe1] text-black"
        style={{
          left: tip.x,
          top: tip.y,
          width: tip.w,
          minHeight: tip.h,
          lineHeight: 1.25,
          padding: 4 * (zoom / 100),
          fontFamily: tip.note.font?.family
            ? `"${tip.note.font.family}", ${CJK_FALLBACK}, system-ui, sans-serif`
            : fontFamily
              ? `"${fontFamily}", ${CJK_FALLBACK}, system-ui, sans-serif`
              : undefined,
          fontSize: (tip.note.font?.sizePx ?? 12) * (zoom / 100),
          fontWeight: tip.note.font?.bold ? 600 : 400,
          fontStyle: tip.note.font?.italic ? "italic" : undefined,
        }}
      >
        <div className="whitespace-pre-wrap break-words">{tip.note.text ?? ""}</div>
      </div>
    </>
  );
}
