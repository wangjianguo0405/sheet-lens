/**
 * Text measurement and line breaking for the canvas grid.
 *
 * Everything the DOM renderer got from the layout engine for free has to be
 * asked for here: the width of a run, where a line would break, where the
 * baseline sits inside a line box, and how much of a too-long value fits before
 * an ellipsis. The results are cached, because a scroll repaints every visible
 * cell and `measureText` is the one call in the paint loop that is not free.
 *
 * The font stack is the one the app's DOM has always used, deliberately
 * character for character: any divergence changes the metrics, and the metrics
 * decide column widths and text fitting.
 */

import { CJK_FALLBACK, LINE_HEIGHT, measureContext } from "@/lib/core/gridMetrics";
import type { RichFont, RichRun } from "@/lib/data/excel";

const STACKS = new Map<string, string>();

/**
 * The font stack a cell draws in. A cell that names a family uses it ahead of
 * the CJK fallbacks; one that does not inherits the workbook's family, and
 * behind that the same browsers-default chain the scroller declared.
 */
export function cellFontStack(cellFamily: string | null, workbookFamily: string | null): string {
  const key = `${cellFamily ?? ""}\u0000${workbookFamily ?? ""}`;
  const known = STACKS.get(key);
  if (known !== undefined) return known;

  const stack = cellFamily
    ? `"${cellFamily}", ${CJK_FALLBACK}`
    : workbookFamily
      ? `"${workbookFamily}", ${CJK_FALLBACK}, system-ui, sans-serif`
      : `${CJK_FALLBACK}, system-ui, sans-serif`;
  if (STACKS.size < CACHE_LIMIT) STACKS.set(key, stack);
  return stack;
}

/**
 * What to reach for when a font family the DrawingML names is not installed.
 * The `charset` decides the script — a Korean or Chinese face should not land
 * in a Japanese UI font — and `panose`/`pitchFamily` say what kind of face it
 * was: serif, sans, monospaced or a script face. A browser consults a font
 * list per character, so listing these after the named face costs nothing when
 * that face is present.
 */
export function shapeFontStack(
  family: string | null | undefined,
  ea?: string | null,
  cs?: string | null,
  panose?: string | null,
  charset?: number | null,
  pitch?: number | null,
): string | undefined {
  const faces = [...new Set([family, ea, cs].filter((face): face is string => !!face))];
  if (faces.length === 0) return undefined;
  const generic = panoseGeneric(panose ?? null, pitch ?? null);
  // The file writes the Windows charset as a signed byte: -128 is ShiftJIS.
  const script = SCRIPT_FALLBACK.get(charset == null ? -1 : charset & 0xff) ?? "";
  return `${faces.map((face) => `"${face}"`).join(", ")}, ${[
    generic,
    script,
    "system-ui",
    "sans-serif",
  ]
    .filter(Boolean)
    .join(", ")}`;
}

const SCRIPT_FALLBACK = new Map<number, string>([
  [128, CJK_FALLBACK], // ShiftJIS
  [129, '"Malgun Gothic", Batang, Gulim, Dotum'], // Hangul
  [130, '"Malgun Gothic", Batang, Gulim, Dotum'], // Johab
  [134, '"Microsoft YaHei", SimSun, SimHei'], // GB2312
  [136, '"Microsoft JhengHei", MingLiU, PMingLiU'], // Big5
]);

function panoseGeneric(panose: string | null, pitch: number | null): string | null {
  if (panose && /^[0-9a-f]{20}$/i.test(panose)) {
    // Panose writes its ten bytes as two hex digits each.
    const kind = parseInt(panose.slice(0, 2), 16);
    const serif = parseInt(panose.slice(2, 4), 16);
    const proportion = parseInt(panose.slice(6, 8), 16);
    // A monospaced proportion is a stronger signal than the family kind.
    if (proportion === 3) return "monospace";
    if (kind === 3) return "cursive";
    if (kind === 4) return "fantasy";
    if (kind === 2) return serif >= 2 && serif <= 9 ? "serif" : "sans-serif";
    return "sans-serif";
  }
  if (pitch !== null) {
    if (pitch & 1) return "monospace";
    switch ((pitch >> 4) & 0xf) {
      case 1:
        return "serif";
      case 3:
        return "monospace";
      case 4:
        return "cursive";
      case 5:
        return "fantasy";
      default:
        return "sans-serif";
    }
  }
  return null;
}

const FONTS = new Map<string, string>();
/** The CSS `font` shorthand for a stack. Weight and slant are left out when normal. */
export function fontString(stack: string, sizePx: number, bold: boolean, italic = false): string {
  const key = `${bold ? 1 : 0}${italic ? 1 : 0}\u0000${sizePx}\u0000${stack}`;
  const known = FONTS.get(key);
  if (known !== undefined) return known;

  const font = `${italic ? "italic " : ""}${bold ? "600 " : ""}${sizePx}px ${stack}`;
  if (FONTS.size < CACHE_LIMIT) FONTS.set(key, font);
  return font;
}

/**
 * Caches are keyed by the whole font string and dropped wholesale if they grow
 * past this, which keeps a long browse of many sheets from pinning every string
 * it ever drew. A single sheet's visible text is far below it.
 */
const CACHE_LIMIT = 20000;

function bounded<K, V>(map: Map<K, V>, key: K, value: V): V {
  if (map.size >= CACHE_LIMIT) map.clear();
  map.set(key, value);
  return value;
}

const WIDTHS = new Map<string, number>();

/** The advance width of `text` in `font`, cached. */
export function textWidth(font: string, text: string): number {
  const key = `${font}\u0000${text}`;
  const known = WIDTHS.get(key);
  if (known !== undefined) return known;

  const context = measureContext();
  let width = 0;
  if (context) {
    context.font = font;
    width = context.measureText(text).width;
  }
  return bounded(WIDTHS, key, width);
}

export interface LineMetrics {
  /** Distance from the alphabetic baseline up to the font's own top. */
  ascent: number;
  descent: number;
  /** The line box height the DOM renderer used: `fontSize * LINE_HEIGHT`. */
  lineHeight: number;
}

const WIN_HEIGHT = new Map<string, number>();

/** Large enough that the canvas's whole-pixel answer keeps four decimals. */
const WIN_PROBE_PX = 1024;

/**
 * The font's win ascent + descent as a multiple of its size.
 *
 * This is the height Excel's shape text builds on: an East Asian run is spaced
 * 1.3 times it, and both a vertical column's thickness and the pitch it stacks
 * characters by are 7/6 of it (see `ShapeText`). The canvas's font bounding box
 * at a large size reports the same pair the font's OS/2 table holds, before the
 * whole-pixel rounding that makes it drift at text sizes.
 */
export function fontWinHeight(font: string, probe = "金"): number {
  const key = `${font}\u0000${probe}`;
  const known = WIN_HEIGHT.get(key);
  if (known !== undefined) return known;
  let ratio = 1;
  const context = measureContext();
  if (context) {
    context.font = `${WIN_PROBE_PX}px ${font}`;
    const measured = context.measureText(probe);
    const sum = measured.fontBoundingBoxAscent + measured.fontBoundingBoxDescent;
    if (Number.isFinite(sum) && sum > 0) ratio = sum / WIN_PROBE_PX;
  }
  return bounded(WIN_HEIGHT, key, ratio);
}

const NORMAL_LINE = new Map<string, number>();

/**
 * The line box the browser gives `line-height: normal` in `font` at `sizePx` —
 * the font's hhea height, which is what Excel uses for a Latin run. A probe
 * element is needed because the canvas exposes only the win metrics, and for
 * some faces the two disagree (Arial's win sum is 1.117 em against a 1.15 em
 * line).
 */
export function normalLineHeight(font: string, sizePx: number): number {
  const key = `${font}\u0000${sizePx}`;
  const known = NORMAL_LINE.get(key);
  if (known !== undefined) return known;
  let height = sizePx * fontWinHeight(font);
  if (typeof document !== "undefined") {
    const probe = document.createElement("div");
    probe.style.cssText = `position:absolute;left:-9999px;top:0;visibility:hidden;white-space:pre;line-height:normal;font-family:${font};font-size:${sizePx}px;`;
    probe.textContent = "M";
    document.body.appendChild(probe);
    const measured = probe.getBoundingClientRect().height;
    probe.remove();
    if (measured > 0) height = measured;
  }
  return bounded(NORMAL_LINE, key, height);
}

const METRICS = new Map<string, LineMetrics>();

/**
 * Where the baseline sits inside a line box, from the font's own bounding box.
 *
 * CSS centres the leading: for a line box of height `H` and a font whose ascent
 * and descent total `A + D`, the space left over is split evenly top and
 * bottom, so the alphabetic baseline lands at `(H - (A + D)) / 2 + A` from the
 * top of the box. The old DOM renderer got this from `line-height: 1.269`; a
 * canvas has to compute it.
 */
export function lineMetrics(font: string, sizePx: number): LineMetrics {
  const key = font;
  const known = METRICS.get(key);
  if (known !== undefined) return known;

  const lineHeight = sizePx * LINE_HEIGHT;
  let ascent = sizePx * 0.8;
  let descent = sizePx * 0.2;
  const context = measureContext();
  if (context) {
    context.font = font;
    const measured = context.measureText("Mg");
    const fontAscent = measured.fontBoundingBoxAscent;
    const fontDescent = measured.fontBoundingBoxDescent;
    if (Number.isFinite(fontAscent) && fontAscent > 0) ascent = fontAscent;
    if (Number.isFinite(fontDescent) && fontDescent >= 0) descent = fontDescent;
  }
  return bounded(METRICS, key, { ascent, descent, lineHeight });
}

/**
 * The value as Excel draws it in a cell that does not wrap: the line breaks are
 * not there at all — not a break, and not a space either, so the text runs on
 * across them. `measureText` charges a space for `\n`, so a value like this has
 * to lose them before anything measures it. Pinned against Excel by rendering
 * `ABC\nDEF` in an unwrapped cell: it comes out exactly as wide as `ABCDEF`,
 * where `ABC DEF` is a space wider (`MS PGothic` 11pt and 20pt alike).
 */
export function flatText(text: string): string {
  return text.replace(/\n/g, "");
}

/**
 * How a line of this text may be broken, in the order the characters appear.
 *
 * Excel breaks after a space and after a hyphen, and anywhere a Japanese
 * character meets its neighbour: a line may end on a kana when the Latin word
 * after it will not fit. A run of Latin text is kept whole so that an
 * identifier moves to the next line rather than being cut in half; only a word
 * wider than a line is broken, which the caller does.
 */
function breakableChunks(paragraph: string): string[] {
  const chunks: string[] = [];
  let at = 0;
  while (at < paragraph.length) {
    if (isCjk(paragraph[at])) {
      chunks.push(paragraph[at]);
      at += 1;
      continue;
    }
    let end = at;
    while (end < paragraph.length && !isCjk(paragraph[end])) {
      const ch = paragraph[end];
      end += 1;
      // The hyphen and the space ride with the word they follow, so both are
      // re-emitted verbatim and a line keeps the hyphen it breaks after.
      if (ch === "-" || /\s/.test(ch)) break;
    }
    chunks.push(paragraph.slice(at, end));
    at = end;
  }
  return chunks;
}

/** Characters a line may break on either side of: kana, kanji, CJK punctuation. */
function isCjk(ch: string): boolean {
  const code = ch.codePointAt(0) ?? 0;
  return (
    (code >= 0x3000 && code <= 0x30ff) ||
    (code >= 0x3400 && code <= 0x4dbf) ||
    (code >= 0x4e00 && code <= 0x9fff) ||
    (code >= 0xff00 && code <= 0xffef)
  );
}

/**
 * The lines a cell's text occupies. A wrapped cell (`whitespace-pre-wrap
 * break-words`) breaks at spaces and, where a single word cannot fit, inside
 * the word, and a break in the value is a line of its own; an unwrapped one is
 * a single line of the whole value, its breaks drawn as nothing.
 *
 * Spaces are preserved rather than collapsed, which is what `pre-wrap` means
 * and what these documents rely on for their indentation runs.
 *
 * `measure` overrides how a slice of the value is measured, for text whose runs
 * carry fonts of their own — a word in a larger font has to wrap where Excel
 * wraps it, not where the cell's own font would have.
 */
export function layoutLines(
  font: string,
  text: string,
  maxWidth: number,
  wrap: boolean,
  measure?: (from: number, to: number) => number,
): string[] {
  if (!wrap) return [flatText(text)];
  if (maxWidth <= 0) return [""];

  const width = measure ?? ((from: number, to: number) => textWidth(font, text.slice(from, to)));
  const lines: string[] = [];
  /** Where the line being built starts in `text`, which is what `measure` takes. */
  let pos = 0;
  for (const paragraph of text.split("\n")) {
    const end = pos + paragraph.length;
    if (paragraph === "") {
      lines.push("");
      pos = end + 1;
      continue;
    }
    let line = "";
    // Where Excel lets a line break: after a space, after a hyphen, and around
    // every character outside a Latin word. A run of Latin text is one word
    // and moves to the next line whole, rather than being cut in half, unless
    // it is wider than a line by itself.
    for (const chunk of breakableChunks(paragraph)) {
      if (width(pos, pos + line.length + chunk.length) <= maxWidth) {
        line += chunk;
        continue;
      }
      if (line !== "") {
        lines.push(line.replace(/\s+$/, ""));
        pos += line.length;
      }
      // The chunk alone may still be too wide — break it mid-word, as
      // `break-words` does.
      let rest = chunk;
      while (rest !== "" && width(pos, pos + rest.length) > maxWidth) {
        let lo = 1;
        let hi = rest.length;
        while (lo < hi) {
          const mid = (lo + hi + 1) >> 1;
          if (width(pos, pos + mid) <= maxWidth) lo = mid;
          else hi = mid - 1;
        }
        lines.push(rest.slice(0, lo));
        rest = rest.slice(lo);
        pos += lo;
      }
      line = rest;
    }
    lines.push(line.replace(/\s+$/, ""));
    pos = end + 1;
  }
  return lines;
}

export interface RunSpan {
  /** Offsets into the string the runs spell out, which is the cell's text. */
  start: number;
  end: number;
  color: string | null;
  /** The run's own font, or null when its whole font comes from the cell. */
  font: RichFont | null;
}

/**
 * Where each run sits inside the string they concatenate to, and what it draws
 * with.
 *
 * Drawing a line in its runs' own fonts and colours means knowing which part of
 * the source each line came from, and the runs are laid out along that same
 * source, so this is the map from one to the other.
 */
export function runSpans(runs: RichRun[]): RunSpan[] {
  const spans: RunSpan[] = [];
  let at = 0;
  for (const run of runs) {
    spans.push({ start: at, end: at + run.text.length, color: run.color, font: run.font ?? null });
    at += run.text.length;
  }
  return spans;
}

/** Drops every measurement cache — call after `document.fonts.ready`. */
export function clearTextCaches(): void {
  WIDTHS.clear();
  METRICS.clear();
  // Font strings themselves are font-independent, so they survive, but the
  // stacks are cheap to rebuild and keeping them in step is simpler.
  STACKS.clear();
  FONTS.clear();
}
