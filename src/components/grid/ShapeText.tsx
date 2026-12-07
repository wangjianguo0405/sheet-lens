import type { ReactNode } from "react";

import { shapeFontStack } from "@/lib/render/canvasText";
import type { Shape } from "@/lib/data/excel";
import { ELLIPSE_TEXT_INSET, PT_TO_PX, flexSide } from "@/components/grid/ShapeLayerGeometry";

/** A shape's text, in the box its anchor gives it. */
export function textOf(shape: Shape, w: number, h: number): ReactNode {
  const text = shape.text;
  if (!text) return null;
  const inset = shape.kind === "ellipse" ? ELLIPSE_TEXT_INSET : 0;
  const tx = w * inset;
  const ty = h * inset;
  const tw = Math.max(0, w - tx * 2);
  const th = Math.max(0, h - ty * 2);
  const justify =
    text.valign === "middle" ? "center" : text.valign === "bottom" ? "flex-end" : "flex-start";
  const align = flexSide(text.align);
  return (
    <foreignObject x={tx} y={ty} width={tw} height={th}>
      <div
        style={{
          display: "flex",
          flexDirection: "column",
          justifyContent: justify,
          alignItems: align,
          width: "100%",
          height: "100%",
          boxSizing: "border-box",
          padding: `${text.insets[1]}px ${text.insets[2]}px ${text.insets[3]}px ${text.insets[0]}px`,
          color: text.color,
          fontSize: text.sizePt * PT_TO_PX,
          fontFamily: shapeFontStack(
            text.family,
            text.ea,
            text.cs,
            text.panose,
            text.charset,
            text.pitch,
          ),
          fontWeight: text.paras.some((para) => para.some((run) => run.bold)) ? 700 : undefined,
          // Excel spaces a shape's lines by the font's own line spacing, which
          // is not 1.2 for the Japanese faces these documents use (Yu Gothic
          // wants about 1.67 em). `normal` asks the browser for the same font
          // metric, and keeps a top-anchored line where Excel draws it.
          lineHeight: "normal",
          // Excel's `wrap="none"` lets the text run past the shape, the way an
          // unstyled cell spills into its neighbours.
          whiteSpace: text.wrap ? "pre-wrap" : "pre",
          overflow: "visible",
          textAlign: text.align,
          wordBreak: "break-word",
        }}
      >
        {text.paras.map((para, index) => {
          const paraAlign = text.aligns?.[index] ?? text.align;
          return (
            // An empty paragraph is a blank line in Excel, and empty blocks have
            // no height of their own — without this a callout's leading blank
            // lines collapse and its text rises into whatever they were clearing.
            // `lh` is the line box the font's own spacing gives, the same unit
            // the text beside it is laid out in.
            <div
              key={index}
              // A right-to-left paragraph's base direction decides how mixed
              // Hebrew/Arabic and Latin text orders itself; Excel keeps `algn`
              // physical, so only the direction changes here.
              dir={text.rtl?.[index] ? "rtl" : undefined}
              style={{
                minHeight: "1lh",
                // `algn` is per paragraph in the file; the container carries
                // the shape's default for the ones that agree with it.
                textAlign: paraAlign,
                alignSelf: flexSide(paraAlign),
              }}
            >
              {para.map((run, runIndex) => (
                <span
                  key={runIndex}
                  style={{
                    fontWeight: run.bold ? 700 : undefined,
                    fontStyle: run.italic ? "italic" : undefined,
                    // A run that names no face keeps the shape's, so this stays
                    // out of the way rather than restating it.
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
        })}
      </div>
    </foreignObject>
  );
}
