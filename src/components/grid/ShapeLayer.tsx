import {
  Fragment,
  memo,
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import { createPortal } from "react-dom";

import { shapeDebugEnabled, subscribeShapeDebug } from "@/lib/ui/debugPanels";
import type { Shape, ShapeAnchor, ShapeArrow, ShapeStroke } from "@/lib/data/excel";
import type { Point } from "@/lib/core/geometry";
import { SHAPE_PATTERN_TILES } from "@/lib/render/shapePatterns";
import {
  loadPresets,
  presetVariants,
  presetsReady,
  resolveCustom,
  resolvePreset,
  type PathFill,
} from "@/lib/model/presetShapes";
import {
  LINE_PRESET,
  PT_TO_PX,
  boxOutline,
  cropId,
  gradientId,
  linearAttrs,
  strokeProps,
} from "@/components/grid/ShapeLayerGeometry";
import { arrowId, arrowShape, arrowSize, arrowTip } from "@/components/grid/ShapeArrows";
import { useMedia } from "@/components/grid/ShapeLayerMedia";
import { textOf } from "@/components/grid/ShapeText";
import { ShapeDebug, type ShapeDebugFacts } from "@/components/grid/ShapeDebug";

export type { ShapeDebugFacts } from "@/components/grid/ShapeDebug";

/**
 * A preset path's fill variant as Excel paints it: `darken`/`darkenLess` scale
 * the colour's channels to 60%/80%, `lighten`/`lightenLess` blend 40%/20%
 * toward white. Measured off Excel's PDF for `smileyFace`, `cube` and `bevel`
 * across accent colours — a smiley's eyes come out 205,174,117 on the
 * #FFC000→#FFDD9C gradient, which is the gradient's own colours at 80%.
 */
function variantColor(color: string, variant: PathFill): string {
  if (!variant || color.length !== 7) return color;
  const shade = variant === "darken" ? 0.6 : variant === "darkenLess" ? 0.8 : null;
  const tint = variant === "lighten" ? 0.4 : variant === "lightenLess" ? 0.2 : null;
  const convert = (value: number) =>
    shade !== null ? value * shade : value + (255 - value) * (tint ?? 0);
  const byte = (index: number) =>
    Math.round(convert(parseInt(color.slice(index, index + 2), 16)))
      .toString(16)
      .padStart(2, "0");
  return `#${byte(1)}${byte(3)}${byte(5)}`.toUpperCase();
}

/** The sheet geometry a shape is placed against. */
export interface ShapeLayerGeometry {
  /** Pixel position of a column's left edge. */
  colX: (col: number) => number;
  /** Pixel position of a sheet row's top edge. A filtered-out row takes its place
   * from the next visible one, so a shape shrinks rather than disappearing. */
  rowY: (row: number) => number;
  /**
   * Whether a column or row takes no space — hidden by the file, by the reader
   * or by a filter. An anchor offset inside it collapses to zero, the way Excel
   * does, so a shape lying wholly inside hidden lines disappears instead of
   * keeping the difference between its two offsets.
   */
  colHidden: (col: number) => boolean;
  rowHidden: (row: number) => boolean;
  /** The data area's size, which the layer is clipped to. */
  width: number;
  height: number;
}

/** Where each shape has been dragged, and the callback while it is being dragged. */
export interface ShapeDrag {
  /**
   * How far each shape has been dragged from where the file puts it, in sheet
   * pixels. Session state only: a shape that covers the cells under it can be
   * moved aside, and nothing is written back.
   */
  offsets?: ReadonlyMap<number, Point>;
  /** Called with a shape's new offset while it is being dragged. */
  onMoveShape?: (index: number, x: number, y: number) => void;
}

export interface ShapeLayerProps {
  shapes: Shape[];
  geometry: ShapeLayerGeometry;
  path: string;
  /**
   * How many times the workbook has been read. A file read again keeps its path
   * and its part names, so this is the only thing that tells the pictures of
   * the new read from the ones cached for the old one.
   */
  revision: number;
  /**
   * A shape whose anchor is inside a frozen band is pinned: the layer is
   * translated by the scroll, so its own position has to add it back. Zero
   * unless the sheet freezes something, which is what keeps a scroll from
   * re-rendering this layer on ordinary sheets.
   */
  frozenRows?: number;
  frozenCols?: number;
  /**
   * The grid's zoom as a factor. A shape's hatch is 8 screen pixels however far
   * the sheet is zoomed — Excel's own behaviour — so the pattern is scaled back
   * by it inside the layer, which the layer's CSS zoom would otherwise carry.
   */
  zoom?: number;
  drag: ShapeDrag;
  /** Read out when Ctrl+Shift+D has switched the hidden panel on. */
  debug?: ShapeDebugFacts | null;
}

/**
 * The shapes and pictures a sheet floats above its cells.
 *
 * One SVG laid over the cells in the same coordinate space, rather than a
 * second scroller: two scrollers drift apart as soon as their widths differ,
 * and the grid has been down that road already.
 */
export const ShapeLayer = memo(function ShapeLayer({
  shapes,
  geometry: { colX, rowY, colHidden, rowHidden, width, height },
  path,
  revision,
  frozenRows = 0,
  frozenCols = 0,
  zoom = 1,
  drag: { offsets, onMoveShape },
  debug,
}: ShapeLayerProps) {
  const parts = useMemo(
    () => shapes.map((shape) => shape.media).filter((part): part is string => part !== null),
    [shapes],
  );
  const media = useMedia(path, parts, revision);
  // Gradients are referenced by id from the shapes that use them, so the layer
  // needs a prefix of its own. React's ids carry colons, which a `url(#…)`
  // fragment cannot.
  const ids = useId().replace(/:/g, "");

  /**
   * The preset table is fetched once per session, and the layer has to redraw
   * when it lands: until then every shape falls back to its own box, which is
   * the right layout and the wrong drawing.
   */
  const [table, setTable] = useState(0);
  void table;
  useEffect(() => {
    if (presetsReady()) return;
    void loadPresets().then(() => setTable((tick) => tick + 1));
  }, []);

  /**
   * The arrowheads this sheet needs, one marker each. Collected rather than
   * emitted per shape, so a hundred arrows share a handful of markers.
   */
  const arrows = useMemo(() => {
    const found = new Map<string, { arrow: ShapeArrow; line: ShapeStroke }>();
    for (const shape of shapes) {
      const line = shape.line;
      if (!line) continue;
      for (const arrow of [line.head, line.tail]) {
        if (arrow) found.set(arrowId(ids, arrow, line), { arrow, line });
      }
    }
    return found;
  }, [shapes, ids]);

  /**
   * One `<pattern>` per distinct hatch. `patternUnits="userSpaceOnUse"` anchors
   * it in the user space of whoever references it — the shape's own translated
   * group — so every shape starts its hatch at its own top-left, which is where
   * Excel puts it. The pattern is scaled back by the layer's zoom: Excel keeps a
   * shape's hatch at 8 screen pixels however far the sheet is zoomed.
   */
  const patterns = useMemo(() => {
    const found = new Map<string, { id: string; kind: string; fg: string; bg: string }>();
    for (const shape of shapes) {
      const pattern = shape.fill?.pattern;
      if (!pattern || !SHAPE_PATTERN_TILES[pattern.kind]) continue;
      const fg = pattern.fg ?? "#000000";
      const bg = pattern.bg ?? "#FFFFFF";
      const key = `${pattern.kind}|${fg}|${bg}`;
      if (!found.has(key)) {
        found.set(key, { id: `${ids}-p${found.size}`, kind: pattern.kind, fg, bg });
      }
    }
    return found;
  }, [shapes, ids]);

  const patternId = (shape: Shape): string | null => {
    const pattern = shape.fill?.pattern;
    if (!pattern) return null;
    return (
      patterns.get(`${pattern.kind}|${pattern.fg ?? "#000000"}|${pattern.bg ?? "#FFFFFF"}`)?.id ??
      null
    );
  };

  /**
   * Each shape's box, in the layer's own pixels. A radial gradient is declared
   * in the `<defs>` above the shapes, so the box has to be known there too —
   * computed once here rather than twice.
   */
  const anchorX = (col: number, off: number) => colX(col) + (colHidden(col) ? 0 : off);
  const anchorY = (row: number, off: number) => rowY(row) + (rowHidden(row) ? 0 : off);
  /**
   * The box an anchor puts on this sheet's own grid. A sized anchor keeps its
   * declared size as written; only a two-cell anchor is measured from cells.
   */
  const anchorBox = (anchor: ShapeAnchor) => {
    switch (anchor.kind) {
      case "twoCell": {
        const x = anchorX(anchor.fromCol, anchor.fromX);
        const y = anchorY(anchor.fromRow, anchor.fromY);
        return {
          x,
          y,
          w: Math.max(0, anchorX(anchor.toCol, anchor.toX) - x),
          h: Math.max(0, anchorY(anchor.toRow, anchor.toY) - y),
        };
      }
      case "oneCell":
        return {
          x: anchorX(anchor.col, anchor.x),
          y: anchorY(anchor.row, anchor.y),
          w: anchor.width,
          h: anchor.height,
        };
      case "absolute":
        return { x: anchor.x, y: anchor.y, w: anchor.width, h: anchor.height };
    }
  };
  /**
   * Each shape's box, in the layer's own pixels. A radial gradient is declared
   * in the `<defs>` above the shapes, so the box has to be known there too —
   * computed once here rather than twice. `outer` is the anchor's own box, of
   * which a grouped shape fills a fraction.
   */
  const boxes = shapes.map((shape) => {
    const outer = anchorBox(shape.anchor);
    const group = shape.group;
    const x = group ? outer.x + group.fx * outer.w : outer.x;
    const y = group ? outer.y + group.fy * outer.h : outer.y;
    const w = group ? group.fw * outer.w : outer.w;
    const h = group ? group.fh * outer.h : outer.h;
    return { x, y, w, h, outer };
  });

  /**
   * The layer's clip: the sheet's extent, or the farthest shape's own edge when
   * that reaches past it. A picture on a sized anchor can be wider than the
   * columns it happens to sit over, and clipping at the extent cut it off.
   */
  const layerW = boxes.reduce((max, box) => Math.max(max, box.x + box.w), width);
  const layerH = boxes.reduce((max, box) => Math.max(max, box.y + box.h), height);

  /**
   * The drag in progress. The pointer is captured on the shape's own `<g>` so
   * it can leave the shape — or the layer's clipped area — without the move
   * stopping, and the offset is reported in sheet pixels, not screen ones.
   */
  const drag = useRef<{
    index: number;
    startX: number;
    startY: number;
    from: Point;
  } | null>(null);
  /**
   * The offsets of a drag still in progress. Kept here rather than lifted on
   * every move: the pointer fires many times a second and this layer is small,
   * while the grid that owns the committed offsets is not. Only the release
   * reports the final position up.
   */
  const [live, setLive] = useState<Map<number, Point>>(() => new Map());

  const beginDrag = (event: React.PointerEvent<SVGGElement>, index: number) => {
    if (event.button !== 0 || !onMoveShape) return;
    event.preventDefault();
    event.stopPropagation();
    // Capture keeps the drag alive when the pointer leaves the shape. A
    // synthetic pointer has no active id to capture, which is not an error here.
    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // no capture; the handlers on the shape still see the move
    }
    drag.current = {
      index,
      startX: event.clientX,
      startY: event.clientY,
      from: live.get(index) ?? offsets?.get(index) ?? { x: 0, y: 0 },
    };
  };

  const dragTo = (event: React.PointerEvent<SVGGElement>) => {
    const current = drag.current;
    if (!current) return;
    const scale = zoom || 1;
    const next = {
      x: current.from.x + (event.clientX - current.startX) / scale,
      y: current.from.y + (event.clientY - current.startY) / scale,
    };
    setLive((all) => new Map(all).set(current.index, next));
  };

  const endDrag = (event: React.PointerEvent<SVGGElement>) => {
    const current = drag.current;
    if (!current) return;
    drag.current = null;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
    const at = live.get(current.index);
    if (at && onMoveShape) onMoveShape(current.index, at.x, at.y);
    setLive((all) => {
      const next = new Map(all);
      next.delete(current.index);
      return next;
    });
  };

  /** Whether the hidden text readout is on; Ctrl+Shift+D flips it. */
  const shapeDebug = useSyncExternalStore(subscribeShapeDebug, shapeDebugEnabled);
  /**
   * Dev builds only — the packaged app ships without the readout at all.
   * `import.meta.env.DEV` is a constant, so everything below it folds away in a
   * release build rather than merely staying hidden.
   */
  const facts = import.meta.env.DEV ? debug : null;

  /**
   * Rows for that readout: the sheet's own numbers first, then every shape it
   * floats — not just the ones with text, since a wrong box is the other half
   * of the same question. The sheet's half is built here, before the early
   * return below, because most sheets have no shapes at all and their facts are
   * the whole of what there is to report. `debugPanels.ts` says how it is
   * switched on.
   */
  const debugRows: string[] = [];
  if (shapeDebug && facts) {
    const sized = [...facts.colWidths.entries()]
      .sort(([a], [b]) => a - b)
      .slice(0, 12)
      .map(([col, px]) => `${col}=${px}px`)
      .join("  ");
    const area = facts.printArea;
    debugRows.push(
      [
        `sheet ${facts.sheet}   ${facts.rows} rows × ${facts.cols} cols   gridlines=${facts.showGrid ? "on" : "off"}`,
        `font ${facts.fontFamily ?? "?"} at ${facts.fontSizePx}px   digit width ${facts.digitWidth}px`,
        `default col ${facts.defaultColChars ?? "?"} chars → ${facts.defaultColPx}px   default row ${facts.defaultRowPx}px`,
        `print area ${area ? `r${area.row} c${area.col} ${area.rows}×${area.cols}` : "none"}   merges ${facts.merges}`,
        `sized columns (${facts.colWidths.size}): ${sized || "none"}`,
        `shapes ${shapes.length}`,
        "",
        `selected cell\n${facts.cellReadout}`,
        "",
        facts.timings,
        "",
      ].join("\n"),
    );
  }

  if (shapes.length === 0) {
    return shapeDebug && facts
      ? createPortal(<ShapeDebug rows={debugRows} />, document.body)
      : null;
  }

  return (
    // Positioning and click-through belong to the caller, which is the only
    // place that knows where the data area starts.
    <svg width={layerW} height={layerH}>
      <defs>
        {shapes.map((shape, index) => {
          const fill = shape.fill;
          if (!fill || fill.stops.length === 0) return null;
          const stopsOf = (paint: (color: string) => string) =>
            fill.stops.map((stop, stopIndex) => (
              <stop
                key={stopIndex}
                offset={stop.pos}
                stopColor={paint(stop.color)}
                stopOpacity={stop.alpha}
              />
            ));
          const radial = fill.radial;
          if (!radial) {
            const id = gradientId(ids, index);
            return (
              <Fragment key={index}>
                <linearGradient id={id} {...linearAttrs(fill.angle)}>
                  {stopsOf((color) => color)}
                </linearGradient>
                {/* A preset's shaded or lightened parts (`smileyFace`'s eyes,
                    `cube`'s sides) darken or lighten their own copy of the fill. */}
                {presetVariants(shape.kind).map((variant) => (
                  <linearGradient
                    key={variant}
                    id={`${id}-${variant}`}
                    {...linearAttrs(fill.angle)}
                  >
                    {stopsOf((color) => variantColor(color, variant))}
                  </linearGradient>
                ))}
              </Fragment>
            );
          }
          const stops = stopsOf((color) => color);
          const [left, top, right, bottom] = radial.focus;
          const cx = left + (1 - left - right) / 2;
          const cy = top + (1 - top - bottom) / 2;
          if (radial.kind === "circle") {
            // A circle through the box's four corners: measured off Excel's own
            // render, `circle` puts the last stop on the corners, not the edges.
            const { w, h } = boxes[index];
            return (
              <radialGradient
                key={index}
                id={gradientId(ids, index)}
                gradientUnits="userSpaceOnUse"
                cx={w * cx}
                cy={h * cy}
                r={Math.max(1, Math.hypot(w / 2, h / 2))}
              >
                {stops}
              </radialGradient>
            );
          }
          // `rect` and `shape` reach the last stop at the box's edges, which is
          // the ellipse an objectBoundingBox gradient inscribes. `shape` follows
          // a non-rectangular outline in Excel; the inscribed ellipse is the
          // closest form SVG offers without a per-shape mask.
          return (
            <radialGradient key={index} id={gradientId(ids, index)} cx={cx} cy={cy} r={0.5}>
              {stops}
            </radialGradient>
          );
        })}
        {[...patterns.values()].map((pattern) => (
          <pattern
            key={pattern.id}
            id={pattern.id}
            width={8}
            height={8}
            patternUnits="userSpaceOnUse"
            patternTransform={`scale(${1 / zoom})`}
          >
            <rect width={8} height={8} fill={pattern.bg} />
            {SHAPE_PATTERN_TILES[pattern.kind].map((row, y) =>
              [...row].map((cell, x) =>
                cell === "#" ? (
                  <rect key={`${x}-${y}`} x={x} y={y} width={1} height={1} fill={pattern.fg} />
                ) : null,
              ),
            )}
          </pattern>
        ))}
        {[...arrows].map(([id, { arrow, line }]) => {
          const { length, half } = arrowSize(arrow, line.width);
          return (
            <marker
              key={id}
              id={id}
              // User units, not stroke widths: the size is worked out here, from
              // the line width and the file's own sm/med/lg.
              markerUnits="userSpaceOnUse"
              markerWidth={length}
              markerHeight={half * 2}
              refX={arrowTip(arrow, length)}
              refY={half}
              // Turned about-face at the start, so one marker serves both ends.
              orient="auto-start-reverse"
              viewBox={`0 0 ${length} ${half * 2}`}
              fill={line.color}
              fillOpacity={line.alpha}
              color={line.color}
            >
              {arrowShape(arrow, length, half)}
            </marker>
          );
        })}
      </defs>
      {shapes.map((shape, index) => {
        const group = shape.group;
        const { x, y, w, h, outer } = boxes[index];
        // A shape in a frozen band stays put while the layer under it scrolls.
        // Excel places a shape by its anchor, so that is what decides its pane.
        // The scroll is added back imperatively — see `CanvasGrid`'s transform
        // step — because this layer does not re-render on a scroll. An absolute
        // anchor names no cell, so its own edge against the frozen boundary
        // decides its pane instead.
        const anchor = shape.anchor;
        const anchorCol =
          anchor.kind === "twoCell"
            ? anchor.fromCol
            : anchor.kind === "oneCell"
              ? anchor.col
              : null;
        const anchorRow =
          anchor.kind === "twoCell"
            ? anchor.fromRow
            : anchor.kind === "oneCell"
              ? anchor.row
              : null;
        const pinnedX =
          anchorCol !== null
            ? anchorCol < frozenCols
            : frozenCols > 0 && outer.x < colX(frozenCols);
        const pinnedY =
          anchorRow !== null
            ? anchorRow < frozenRows
            : frozenRows > 0 && outer.y < rowY(frozenRows);

        if (shapeDebug && facts) {
          const describe =
            anchor.kind === "twoCell"
              ? `cells col ${anchor.fromCol}+${anchor.fromX.toFixed(1)}, row ${anchor.fromRow}+${anchor.fromY.toFixed(1)} → col ${anchor.toCol}+${anchor.toX.toFixed(1)}, row ${anchor.toRow}+${anchor.toY.toFixed(1)}`
              : anchor.kind === "oneCell"
                ? `cell col ${anchor.col}+${anchor.x.toFixed(1)}, row ${anchor.row}+${anchor.y.toFixed(1)} · fixed ${anchor.width.toFixed(1)}×${anchor.height.toFixed(1)}`
                : `absolute (${anchor.x.toFixed(1)}, ${anchor.y.toFixed(1)}) · fixed ${anchor.width.toFixed(1)}×${anchor.height.toFixed(1)}`;
          const lines = [
            `${index + 1}. ${shape.kind}  box ${w.toFixed(1)}×${h.toFixed(1)} @ (${x.toFixed(1)}, ${y.toFixed(1)})`,
            group
              ? `   in group: ${describe} · ${outer.w.toFixed(1)}×${outer.h.toFixed(1)} · at ${group.fx.toFixed(3)},${group.fy.toFixed(3)} · ${group.fw.toFixed(3)}×${group.fh.toFixed(3)}`
              : `   anchor: ${describe}`,
          ];
          if (shape.text) {
            const t = shape.text;
            const [l, top, r, b] = t.insets;
            lines.push(
              `   insets l${l.toFixed(1)} t${top.toFixed(1)} r${r.toFixed(1)} b${b.toFixed(1)} → text ${(w - l - r).toFixed(1)}×${(h - top - b).toFixed(1)}`,
              `   wrap=${t.wrap} size=${t.sizePt}pt (${(t.sizePt * PT_TO_PX).toFixed(2)}px) align=${t.align} valign=${t.valign}${t.vert ? ` vert=${t.vert}` : ""}`,
              ...t.paras.map(
                (para, i) => `   p${i}: ${para.map((run) => run.text).join("") || "(blank line)"}`,
              ),
            );
          }
          debugRows.push(lines.join("\n"));
        }
        // A connector is anchored between two cells on the *same* row or column
        // whenever it runs perfectly straight, so it is exactly zero in one
        // direction. Dropping it like an empty box would lose most of them.
        const flat = LINE_PRESET.test(shape.kind);
        if (w <= 0 && h <= 0) return null;
        if (!flat && (w <= 0 || h <= 0)) return null;

        // Excel encodes a shape that only *looks* unrotated as `rot="180"` plus
        // both flips — two half-turns that cancel — so the flips have to be kept
        // alongside the rotation. Dropping them (to "keep the text readable")
        // turns the label upside down, which is exactly what makes these callouts
        // look reversed. SVG applies a transform list outside-in, matching the
        // order OOXML defines: flip first, then rotate.
        //
        // The frame the geometry is drawn in, which is not always the anchor's:
        // Excel writes the *unrotated* geometry into a frame that `rot` has
        // already turned, so a quarter turn means the geometry belongs in that
        // box **transposed** and is turned onto the anchor from there. Drawing
        // straight into the anchor laid every quarter-turned connector on its
        // side, ends in the wrong corners — and only where the box is far from
        // square, which is why the squarer ones looked right.
        const quarter = Math.abs(shape.rot) % 180 === 90;
        const gw = quarter ? h : w;
        const gh = quarter ? w : h;

        const placement = [
          shape.rot ? `rotate(${shape.rot} ${w / 2} ${h / 2})` : "",
          quarter ? `translate(${(w - gw) / 2} ${(h - gh) / 2})` : "",
          shape.flipH || shape.flipV
            ? `translate(${gw / 2} ${gh / 2}) scale(${shape.flipH ? -1 : 1} ${shape.flipV ? -1 : 1}) translate(${-gw / 2} ${-gh / 2})`
            : "",
        ]
          .filter(Boolean)
          .join(" ");
        // Excel reflects a flipped shape's geometry but never its text: glyphs
        // stay upright and the lines or columns keep their order (measured on
        // a flipH vertical text box and a flipV horizontal one). Both flips at
        // once are a half turn, so that part still turns the text — the way
        // Excel writes an unrotated-looking callout as `rot="180"` with both.
        const textPlacement = [
          shape.rot ? `rotate(${shape.rot} ${w / 2} ${h / 2})` : "",
          quarter ? `translate(${(w - gw) / 2} ${(h - gh) / 2})` : "",
          shape.flipH && shape.flipV
            ? `translate(${gw / 2} ${gh / 2}) scale(-1 -1) translate(${-gw / 2} ${-gh / 2})`
            : "",
        ]
          .filter(Boolean)
          .join(" ");

        const hatch = patternId(shape);
        const fillValue = shape.fill
          ? shape.fill.stops.length > 0
            ? `url(#${gradientId(ids, index)})`
            : hatch
              ? `url(#${hatch})`
              : shape.fill.color
          : "none";
        /** A path painted with its preset's fill variant, when it names one. */
        const pathFill = (variant: PathFill | undefined): string => {
          if (!variant || !shape.fill) return fillValue;
          if (shape.fill.stops.length > 0 && !shape.fill.radial) {
            return `url(#${gradientId(ids, index)}-${variant})`;
          }
          return variantColor(shape.fill.color, variant);
        };
        /** The shape's own paths, else the preset's, else its outline. */
        const paths = (shape.custom ? resolveCustom(shape.custom, gw, gh) : null) ??
          resolvePreset(shape.kind, gw, gh, shape.adjust) ?? [boxOutline(gw, gh)];

        const image = shape.media ? media.get(shape.media) : undefined;
        // Excel stretches a picture to its anchor unless it was cropped:
        // `srcRect` cuts a fraction off each side, so the drawn image is larger
        // than the box by exactly that much and is clipped to it.
        const [cropL, cropT, cropR, cropB] = shape.crop ?? [0, 0, 0, 0];
        const keepX = 1 - cropL - cropR;
        const keepY = 1 - cropT - cropB;
        const imageW = keepX > 0.001 ? gw / keepX : gw;
        const imageH = keepY > 0.001 ? gh / keepY : gh;

        const moved = live.get(index) ?? offsets?.get(index);
        const mx = x + (moved?.x ?? 0);
        const my = y + (moved?.y ?? 0);

        return (
          <g
            key={index}
            data-shape-x={mx}
            data-shape-y={my}
            data-pin-x={pinnedX ? "1" : undefined}
            data-pin-y={pinnedY ? "1" : undefined}
            transform={`translate(${mx} ${my})`}
            // A shape takes the pointer so it can be dragged off whatever it
            // covers; the layer stays click-through everywhere else.
            style={onMoveShape ? { pointerEvents: "auto", cursor: "move" } : undefined}
            onPointerDown={(event) => beginDrag(event, index)}
            onPointerMove={dragTo}
            onPointerUp={endDrag}
            onPointerCancel={endDrag}
          >
            <g transform={placement || undefined}>
              {/* A chart or table frame is anchored like a shape but has contents
                  we do not read, so only its outline is drawn. */}
              {image ? (
                <g clipPath={shape.crop ? `url(#${cropId(ids, index)})` : undefined}>
                  {shape.crop ? (
                    <clipPath id={cropId(ids, index)}>
                      <rect width={gw} height={gh} />
                    </clipPath>
                  ) : null}
                  <image
                    href={`data:${image.mime};base64,${image.data}`}
                    x={keepX > 0.001 ? -cropL * imageW : 0}
                    y={keepY > 0.001 ? -cropT * imageH : 0}
                    width={imageW}
                    height={imageH}
                    preserveAspectRatio="none"
                  />
                </g>
              ) : shape.kind === "frame" ? (
                // A chart or table frame has contents we do not read, so only
                // its outline is drawn.
                <rect width={gw} height={gh} fill="none" {...strokeProps(shape.line)} />
              ) : (
                <g
                  {...strokeProps(shape.line)}
                  // An arrowhead belongs at the end of the one path a connector
                  // resolves to; a preset that draws several gets none.
                  markerStart={
                    paths.length === 1 && shape.line?.head
                      ? `url(#${arrowId(ids, shape.line.head, shape.line)})`
                      : undefined
                  }
                  markerEnd={
                    paths.length === 1 && shape.line?.tail
                      ? `url(#${arrowId(ids, shape.line.tail, shape.line)})`
                      : undefined
                  }
                >
                  {paths.map((path, part) => (
                    <path
                      key={part}
                      d={path.d}
                      fill={path.filled ? pathFill(path.variant) : "none"}
                      fillOpacity={path.filled ? shape.fill?.alpha : undefined}
                      stroke={path.stroked ? undefined : "none"}
                    />
                  ))}
                </g>
              )}
            </g>
            <g transform={textPlacement || undefined}>{textOf(shape, gw, gh)}</g>
          </g>
        );
      })}
      {shapeDebug && facts && createPortal(<ShapeDebug rows={debugRows} />, document.body)}
    </svg>
  );
});
