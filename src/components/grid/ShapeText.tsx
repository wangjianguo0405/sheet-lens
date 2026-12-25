import type { CSSProperties, ReactNode } from "react";

import { fontWinHeight, normalLineHeight, shapeFontStack } from "@/lib/render/canvasText";
import { CJK_FALLBACK, hasWideChar } from "@/lib/core/gridMetrics";
import type { Shape, ShapeText, ShapeTextVert } from "@/lib/data/excel";
import { ELLIPSE_TEXT_INSET, PT_TO_PX, flexSide } from "@/components/grid/ShapeLayerGeometry";

/**
 * How Excel lays text out for the vertical `bodyPr/@vert` settings, as CSS
 * writing modes. (`vert270` is not one of them: it turns a horizontal block a
 * quarter counter-clockwise instead, which browsers' `sideways` does not do —
 * Chromium turns the glyphs clockwise even in `vertical-lr`.)
 *
 * Text reads down a column and columns follow the block axis — right to left
 * for the `-rl` modes, left to right for the `-lr` ones. `upright` keeps every
 * character standing in a full cell (Excel's Stacked settings,
 * `wordArtVertRtl` among them); `mixed` stands CJK up and turns Latin on its
 * side (`eaVert`, `mongolianVert`); `sideways` turns every glyph clockwise
 * (`vert`).
 */
interface TextFlow {
  writingMode: "vertical-rl" | "vertical-lr";
  orientation: "upright" | "mixed" | "sideways";
  /** Whether every character stands in a full cell of the column's pitch. */
  upright: boolean;
}

const TEXT_FLOWS: Record<Exclude<ShapeTextVert, "vert270">, TextFlow> = {
  vert: { writingMode: "vertical-rl", orientation: "sideways", upright: false },
  eaVert: { writingMode: "vertical-rl", orientation: "mixed", upright: false },
  mongolianVert: { writingMode: "vertical-lr", orientation: "mixed", upright: false },
  wordArtVert: { writingMode: "vertical-lr", orientation: "upright", upright: true },
  wordArtVertRtl: { writingMode: "vertical-rl", orientation: "upright", upright: true },
};

/** The direction whose text reads bottom to top. */
const UPWARD = "vert270";

/**
 * Excel's single-line height for shape text, per em of the font.
 *
 * Measured against Excel: an East Asian run is spaced 1.3 times the font's win
 * ascent + descent (SimSun 12pt → 15.6pt, Yu Gothic 12pt → 20.08pt); a Latin
 * run keeps the font's hhea height, which is the browser's `line-height:
 * normal`.
 */
function horizontalPitch(stack: string, sizePx: number, ea: boolean): number {
  return ea ? sizePx * fontWinHeight(stack, "金") * 1.3 : normalLineHeight(stack, sizePx);
}

const SIMSUN_PITCH = 310 / 256;
const YU_GOTHIC_PITCH = 1.7595;

/**
 * Excel's stacked pitch — the thickness of a vertical column and the step from
 * one upright character (or column) to the next — per em of the font.
 *
 * Seven sixths of the font's win sum fit every face measured except two, whose
 * pitch Excel takes from elsewhere: SimSun stacks at 310/256 em and Yu Gothic
 * at 1.7595 em (all its weights; Yu Gothic UI follows the rule again).
 */
function verticalPitch(names: (string | null | undefined)[], stack: string, ea: boolean): number {
  const plain = names
    .filter((name): name is string => !!name)
    .map((name) => name.normalize("NFKC").toLowerCase().replace(/\s+/g, ""));
  if (plain.some((name) => ["宋体", "simsun", "nsimsun", "新宋体"].includes(name)))
    return SIMSUN_PITCH;
  if (
    plain.some(
      (name) => (name.includes("yugothic") || name.includes("游ゴシック")) && !name.includes("ui"),
    )
  ) {
    return YU_GOTHIC_PITCH;
  }
  return fontWinHeight(stack, ea ? "金" : "M") * (7 / 6);
}

/** A shape's text, in the box its anchor gives it. */
export function textOf(shape: Shape, w: number, h: number): ReactNode {
  const text = shape.text;
  if (!text) return null;
  const inset = shape.kind === "ellipse" ? ELLIPSE_TEXT_INSET : 0;
  const tx = w * inset;
  const ty = h * inset;
  const tw = Math.max(0, w - tx * 2);
  const th = Math.max(0, h - ty * 2);
  const turned = text.vert === UPWARD;
  const flow = text.vert && text.vert !== UPWARD ? TEXT_FLOWS[text.vert] : null;
  // The face the text is actually drawn in may be named only on the runs (a
  // plain text box writes no shape-wide default), so the metrics follow the
  // first run that names one, and fall back to the shape's own.
  const first = text.paras
    .flatMap((para) => para)
    .find((one) => !!one.text && !!(one.family || one.ea || one.cs));
  const face = {
    family: first?.family ?? text.family,
    ea: first?.ea ?? text.ea,
    cs: first?.cs ?? text.cs,
    panose: first?.panose ?? text.panose,
    charset: first?.charset ?? text.charset,
    pitch: first?.pitch ?? text.pitch,
  };
  const family = shapeFontStack(
    text.family,
    text.ea,
    text.cs,
    text.panose,
    text.charset,
    text.pitch,
  );
  const stack =
    shapeFontStack(face.family, face.ea, face.cs, face.panose, face.charset, face.pitch) ??
    CJK_FALLBACK;
  const sizePx = text.sizePt * PT_TO_PX;
  const ea = text.paras.some((para) => para.some((run) => hasWideChar(run.text)));
  const linePitch = horizontalPitch(stack, sizePx, ea);
  const columnPitch = sizePx * verticalPitch([face.family, face.ea, face.cs], stack, ea);
  const basePitch = flow ? columnPitch : linePitch;
  // In a vertical flow the flex box's main axis is the block axis (the columns)
  // and its cross axis the inline one (down a column), so `anchor` places the
  // columns across the box and `algn` moves the text along them — which is the
  // same pair of flex properties laid out logically. The quarter-turned
  // `vert270` lays a horizontal block out and turns it, so its `algn` stays
  // text alignment and `anchor` line stacking, as Excel's own measurements show.
  const justify =
    text.valign === "middle" ? "center" : text.valign === "bottom" ? "flex-end" : "flex-start";
  const align = flexSide(text.align);
  const common: CSSProperties = {
    display: "flex",
    flexDirection: "column",
    justifyContent: justify,
    alignItems: align,
    color: text.color,
    fontSize: sizePx,
    fontFamily: family,
    fontWeight: text.paras.some((para) => para.some((run) => run.bold)) ? 700 : undefined,
    // Excel spaces a shape's lines by the font's own metric times 1.3 for an
    // East Asian face (a Latin face keeps its own line height), and stacks a
    // vertical column by the same calculation's 7/6 — not the browser's
    // `normal`, which is the hhea height alone.
    lineHeight: `${basePitch}px`,
    // Excel's `wrap="none"` lets the text run past the shape, the way an
    // unstyled cell spills into its neighbours.
    whiteSpace: text.wrap ? "pre-wrap" : "pre",
    overflow: "visible",
    wordBreak: "break-word",
  };
  const paragraphs = text.paras.map((para, index) => {
    const paraAlign = text.aligns?.[index] ?? text.align;
    const lineHeight = lineHeightOf(text, index, basePitch);
    const style: CSSProperties = {
      // An empty paragraph is a blank line in Excel, and empty blocks have no
      // height of their own — without this a callout's leading blank lines
      // collapse and its text rises into whatever they were clearing. `lh` is
      // the line box the font's own spacing gives, the same unit the text
      // beside it is laid out in. A column flows across the block axis, so a
      // vertical one needs a width instead.
      [flow ? "minWidth" : "minHeight"]: "1lh",
      lineHeight: `${lineHeight}px`,
      // `algn` is per paragraph in the file; the container carries the shape's
      // default for the ones that agree with it.
      textAlign: flow ? sideToAlign(flexSide(paraAlign)) : paraAlign,
      alignSelf: flexSide(paraAlign),
    };
    if (flow?.upright) {
      // The browser gives an upright character a one-em cell and keeps
      // line-height for the column's thickness alone; Excel stacks every
      // character at the column pitch, so the gap is added between them.
      style.letterSpacing = `${lineHeight - sizePx}px`;
    }
    return (
      <div
        key={index}
        // A right-to-left paragraph's base direction decides how mixed
        // Hebrew/Arabic and Latin text orders itself; Excel keeps `algn`
        // physical, so only the direction changes here. A vertical column
        // always runs top to bottom, whatever the paragraph's direction is.
        dir={!flow && text.rtl?.[index] ? "rtl" : undefined}
        style={style}
      >
        {para.map((run, runIndex) => (
          <span
            key={runIndex}
            style={{
              fontWeight: run.bold ? 700 : undefined,
              fontStyle: run.italic ? "italic" : undefined,
              // A run that names no face keeps the shape's, so this stays out
              // of the way rather than restating it.
              fontFamily: shapeFontStack(
                run.family,
                run.ea,
                run.cs,
                run.panose,
                run.charset,
                run.pitch,
              ),
            }}
          >
            {run.text}
          </span>
        ))}
      </div>
    );
  });
  const [left, top, right, bottom] = text.insets;
  return (
    <foreignObject x={tx} y={ty} width={tw} height={th}>
      {turned ? (
        // `vert270`: a horizontal block laid out in the box turned on its side
        // and turned back a quarter counter-clockwise. Its first line ends up
        // along the left edge, read bottom to top; `left`/`right` insets pad
        // the line stacking, `top`/`bottom` the reading direction.
        <div
          style={{
            ...common,
            position: "absolute",
            left,
            top: th - bottom,
            width: Math.max(0, th - top - bottom),
            height: Math.max(0, tw - left - right),
            transform: "rotate(-90deg)",
            transformOrigin: "0 0",
            textAlign: text.align,
          }}
        >
          {paragraphs}
        </div>
      ) : (
        <div
          style={{
            ...common,
            width: "100%",
            height: "100%",
            boxSizing: "border-box",
            padding: `${top}px ${right}px ${bottom}px ${left}px`,
            textAlign: flow ? undefined : text.align,
            writingMode: flow?.writingMode,
            textOrientation: flow?.orientation,
          }}
        >
          {paragraphs}
        </div>
      )}
    </foreignObject>
  );
}

/**
 * One paragraph's line box: `a:lnSpc` when the paragraph names one — an exact
 * size in points, or a multiple of the single-line height the shape's font
 * gives.
 */
function lineHeightOf(text: ShapeText, index: number, basePitch: number): number {
  const spacing = text.lineSpacing?.[index];
  if (!spacing) return basePitch;
  return spacing.kind === "points" ? spacing.value * PT_TO_PX : spacing.value * basePitch;
}

/** A flex side back as the inline-axis keyword a vertical line aligns by. */
function sideToAlign(side: "flex-start" | "center" | "flex-end"): "start" | "center" | "end" {
  return side === "flex-start" ? "start" : side === "flex-end" ? "end" : "center";
}
