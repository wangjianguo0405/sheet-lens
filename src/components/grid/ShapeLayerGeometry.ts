import type { ShapeStroke } from "@/lib/data/excel";
import type { PresetPath } from "@/lib/model/presetShapes";

/** Each gradient needs its own id; shapes are addressed by position in the list. */
export function gradientId(prefix: string, index: number): string {
  return `${prefix}-g${index}`;
}

/** A cropped picture is clipped to its shape's box, so it needs an id too. */
export function cropId(prefix: string, index: number): string {
  return `${prefix}-c${index}`;
}

/**
 * Presets whose box may be perfectly flat — a connector run along a single row
 * or column is exactly zero high, and dropping it would lose most of them.
 */
export const LINE_PRESET = /(Connector|^line$)/;

/**
 * What a shape falls back to when the table has nothing for it — an unknown
 * preset, or the moment before the table finishes loading. Drawn as an outline
 * of its own box: the layout is right, and it cannot hide the cells under it.
 */
export function boxOutline(w: number, h: number): PresetPath {
  return { d: `M0 0H${w}V${h}H0Z`, filled: false, stroked: true };
}

/** Points to pixels: the same 96/72 Excel works in. */
export const PT_TO_PX = 4 / 3;

/**
 * Excel's preset dash names as SVG dash arrays. The lengths are Excel's own, in
 * multiples of the stroke width — which is why they have to be multiplied by it
 * here: a `dash` array written as plain pixels turns a 4px border into an
 * almost solid line, where Excel draws long dashes.
 */
const DASHES: Record<string, number[]> = {
  solid: [],
  dash: [4, 3],
  dashDot: [4, 3, 1, 3],
  lgDash: [8, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDash: [3, 1],
  sysDot: [1, 1],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

function dashArray(dash: string | null, width: number): string | undefined {
  const pattern = dash ? DASHES[dash] : undefined;
  if (!pattern || pattern.length === 0) return undefined;
  return pattern.map((part) => Number((part * width).toFixed(2))).join(" ");
}

/**
 * Excel gives a linear gradient as a direction in degrees, clockwise from
 * pointing right. SVG wants the two ends of the line it runs along, in the
 * shape's own 0-to-1 box — which is the unit SVG already uses.
 */
export function linearAttrs(angle: number) {
  const radians = (angle * Math.PI) / 180;
  const dx = Math.cos(radians) / 2;
  const dy = Math.sin(radians) / 2;
  return { x1: 0.5 - dx, y1: 0.5 - dy, x2: 0.5 + dx, y2: 0.5 + dy };
}

/** Presentation attributes an SVG element inherits down to its children. */
interface StrokeAttrs {
  stroke?: string;
  strokeWidth?: number;
  strokeOpacity?: number;
  strokeDasharray?: string;
  strokeLinecap?: "butt";
  strokeLinejoin?: "miter" | "round" | "bevel";
  strokeMiterlimit?: number;
}

export function strokeProps(line: ShapeStroke | null): StrokeAttrs {
  if (!line) return { stroke: "none" };
  return {
    stroke: line.color,
    strokeWidth: line.width,
    strokeOpacity: line.alpha,
    strokeDasharray: dashArray(line.dash, line.width),
    strokeLinecap: "butt",
    strokeLinejoin: line.join ?? "miter",
    // SVG's own default limit is 4; Excel draws mitered joins out to 8.
    strokeMiterlimit: line.miterLimit ?? 8,
  };
}

export function flexSide(align: string): "center" | "flex-end" | "flex-start" {
  return align === "center" ? "center" : align === "right" ? "flex-end" : "flex-start";
}

/**
 * An ellipse lays its text in the inscribed rectangle — the sides come in by
 * `1 − 1/√2` of the box in total, half of that at each edge — rather than in
 * the box itself. Measured against Excel: seven `●` shapes came out at
 * `box + 0.1in + 0.14645·w` horizontally and `box + 0.05in + 0.14645·h`
 * vertically, while a callout and a text box used the full frame.
 */
export const ELLIPSE_TEXT_INSET = (1 - 1 / Math.SQRT2) / 2;
