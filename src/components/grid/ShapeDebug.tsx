import { useEffect, useRef, useState } from "react";

import { copyText } from "@/lib/ui/clipboard";
import type { CellRect } from "@/lib/core/geometry";

/**
 * What the hidden readout says about the sheet itself, gathered by the grid
 * because that is where the layout is known. See `debugPanels.ts`.
 */
export interface ShapeDebugFacts {
  sheet: string;
  rows: number;
  cols: number;
  fontFamily: string | null;
  fontSizePx: number;
  /** The workbook font's digit width, measured — the unit column widths use. */
  digitWidth: number;
  defaultColChars: number | null;
  defaultColPx: number;
  defaultRowPx: number;
  showGrid: boolean;
  merges: number;
  /** Columns the file sized explicitly, in pixels. */
  colWidths: Map<number, number>;
  printArea: CellRect | null;
  /** The selected cell's resolved style, already laid out as printed. */
  cellReadout: string;
  /** What the last frame repainted, how long each layer took, and what it drew. */
  timings: string;
}

/**
 * The hidden text readout, in the portal so it is not caught by the grid's
 * scroll, zoom or clipping.
 *
 * The font is read back from the DOM rather than passed down: a shape's text
 * names no family of its own in the file, so what it actually renders in is
 * whatever it inherits — and the browser's fallback is not the file's.
 */
export function ShapeDebug({ rows }: { rows: string[] }) {
  const readout = rows.join("\n");
  const [font, setFont] = useState("");
  const [copied, setCopied] = useState(false);
  const box = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const inherited = box.current?.parentElement;
    const computed = inherited ? getComputedStyle(inherited).font : "";
    if (computed) setFont(computed);
    if (readout) console.log(`sheet-lens debug\n${computed}\n${readout}`);
  }, [readout]);

  if (rows.length === 0) return null;
  const body = `inherited font: ${font || "…"}\n\n${readout}`;
  return (
    // Focusable, and not click-through: the readout is meant to be read, scrolled
    // and copied out, and Ctrl+C is caught by the grid while that has focus.
    <div
      ref={box}
      tabIndex={0}
      className="fixed right-2 bottom-9 z-50 flex max-h-[60vh] w-[34rem] flex-col rounded-sm border border-border bg-background/95 font-mono text-[10px] leading-snug text-foreground shadow-lg outline-none select-text"
    >
      <div className="flex shrink-0 items-center gap-2 border-b border-border px-2 py-1 font-sans">
        <span className="font-semibold">sheet-lens debug</span>
        <span className="text-muted-foreground">Ctrl+Shift+D hides this</span>
        <button
          type="button"
          onClick={() => {
            void copyText(body).then((ok) => {
              setCopied(ok);
              window.setTimeout(() => setCopied(false), 1200);
            });
          }}
          className="ml-auto rounded-sm border border-border px-1.5 py-0.5 hover:bg-accent"
        >
          {copied ? "copied" : "copy"}
        </button>
      </div>
      <div className="min-h-0 overflow-auto p-2 whitespace-pre-wrap">{body}</div>
    </div>
  );
}
