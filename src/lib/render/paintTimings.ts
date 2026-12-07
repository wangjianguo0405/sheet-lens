import type { PaintStats } from "@/lib/render/gridView";

export interface PaintTimings {
  overlayMs: number;
  layers: number;
  /** The last base pass's own counts. An overlay-only frame keeps them. */
  stats: PaintStats | null;
  base: number[];
  surface: number[];
  text: number[];
  /** Cells the pass walked. Recorded alongside the timings so a median cell
   *  count can be quoted with the median time — the last pass's own count can
   *  belong to a different scroll position than the window's timings do. */
  cells: number[];
}

/**
 * A rolling window of base passes.
 *
 * One frame's `performance.now()` swings by a quarter either way — a dev build,
 * a JIT that has not warmed up, a GC that fired mid-pass — so a single sample
 * says nothing about whether a change helped. The readout reports the window's
 * median instead, which is stable enough to compare two builds by.
 */
export const PERF_SAMPLES = 60;

export function record(samples: number[], value: number): void {
  samples.push(value);
  if (samples.length > PERF_SAMPLES) samples.shift();
}

/** `fraction` of 0 gives the minimum, 0.5 the median, 1 the maximum. */
export function percentile(samples: number[], fraction: number): number {
  if (samples.length === 0) return 0;
  const sorted = [...samples].sort((a, b) => a - b);
  return sorted[Math.min(sorted.length - 1, Math.floor(fraction * sorted.length))];
}

/** What the hidden readout (Ctrl+Shift+D) prints about the paint pass. */
export function describePaint(timing: PaintTimings): string {
  if (timing.layers === 0) return "nothing painted yet";

  const lines = [
    // An overlay-only frame never runs the base pass, so it has no base time of
    // its own. Saying so matters: the 0.0ms reads as "free" otherwise.
    timing.layers === 2
      ? `paint 2 layers — overlay ${timing.overlayMs.toFixed(1)}ms`
      : `paint overlay only — ${timing.overlayMs.toFixed(1)}ms; the base pass did not run this frame`,
  ];

  // The window is reported whatever the last frame was. A click paints only the
  // overlay, and a click is exactly when this is recomputed — skipping the
  // window there hid the scroll that had just been measured.
  const n = timing.base.length;
  if (n === 0) {
    lines.push("  no base pass yet — scroll the sheet, then read again");
    return lines.join("\n");
  }

  const { stats } = timing;
  lines.push(
    `  base, last ${n} pass${n === 1 ? "" : "es"}: median ${percentile(timing.base, 0.5).toFixed(1)}ms` +
      `   min ${percentile(timing.base, 0).toFixed(1)}ms` +
      `   p95 ${percentile(timing.base, 0.95).toFixed(1)}ms`,
    // Medians here rather than the last pass's split: one frame's split swings
    // as much as the total does.
    `  median split: surface ${percentile(timing.surface, 0.5).toFixed(1)}ms / text ${percentile(timing.text, 0.5).toFixed(1)}ms` +
      `   over a median ${percentile(timing.cells, 0.5)} cells walked`,
  );
  if (stats) {
    const cells = stats.rows * stats.cols;
    lines.push(
      `  the pass just measured: ${stats.rows} rows × ${stats.cols} cols = ${cells} cells, ` +
        `${stats.texts} of them holding text; ${stats.spans} merges and runs drawn as one box`,
      `  its style lookups: ${stats.styleResolved} resolved for real, ${stats.styleMemoHits} from the memo` +
        ` — ${((stats.styleResolved + stats.styleMemoHits) / Math.max(1, cells)).toFixed(1)} per cell`,
      // The two halves of the surface pass, side by side: how many rectangles it
      // drew, and how long the whole pass was. Whichever of the two the time
      // tracks is the one worth attacking.
      `  its drawing: ${stats.surfaceFills} rectangles filled (${(stats.surfaceFills / Math.max(1, cells)).toFixed(1)} per cell)`,
    );
  }
  return lines.join("\n");
}
