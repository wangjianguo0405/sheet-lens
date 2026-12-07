import type { Cell, CellStyle, RichRun } from "@/lib/data/excel";
import type { CanvasTheme } from "@/lib/render/canvasTheme";
import {
  cellFontStack,
  flatText,
  fontString,
  layoutLines,
  lineMetrics,
  runSpans,
  textWidth,
  type RunSpan,
} from "@/lib/render/canvasText";
import {
  CELL_PAD_LEFT,
  CELL_PAD_RIGHT,
  decorationFor,
  horizontalOf,
  indentPadding,
  type Decoration,
} from "@/lib/core/gridMetrics";
import type { Rect } from "@/lib/core/geometry";
import type { GridView } from "@/lib/render/gridView";

/** The text colour a cell's kind asks for, when the style states none. */
function textColor(
  style: CellStyle | null,
  kind: Cell["kind"] | undefined,
  theme: CanvasTheme,
): string {
  if (style?.color) return style.color;
  if (kind === "bool") return theme.mutedForeground;
  if (kind === "error") return theme.destructive;
  return theme.foreground;
}

/** The padding an indent adds, with the defaults for the sides it leaves out. */
export function pads(
  view: GridView,
  style: CellStyle | null,
  kind: Cell["kind"] | undefined,
): { left: number; right: number } {
  const indent = indentPadding(style, kind, {
    fontPx: view.workbookFontSizePx,
    family: view.workbookFontFamily,
  });
  return {
    left: indent.paddingLeft ?? CELL_PAD_LEFT,
    right: indent.paddingRight ?? CELL_PAD_RIGHT,
  };
}

/** The stack a cell's text draws in, which its font is built from. */
function cellFontStackFor(view: GridView, style: CellStyle | null): string {
  return cellFontStack(style?.family ?? null, view.workbookFontFamily);
}

/** The cell's font, as the paint passes and the fitting both need it. */
export function cellFont(view: GridView, style: CellStyle | null): string {
  return fontString(
    cellFontStackFor(view, style),
    style?.sizePx ?? view.workbookFontSizePx,
    style?.bold ?? false,
    style?.italic ?? false,
  );
}

/** The family the cell's stack starts with, whose metrics the decorations use. */
function cellFontFamily(view: GridView, style: CellStyle | null): string | null {
  return style?.family ?? view.workbookFontFamily;
}

/**
 * The underline and strikethrough a cell — or one run of its text — draws.
 *
 * Canvas has no `text-decoration`, so the geometry comes from the font's own
 * metrics — measured off Excel's own PDF, see `decorationFor`. Both rules span
 * the ink they belong to rather than the cell, which is what lets a run inside a
 * sentence be underlined on its own.
 */
function paintDecoration(
  ctx: CanvasRenderingContext2D,
  metrics: Decoration,
  left: number,
  width: number,
  baseline: number,
  sizePx: number,
  color: string,
  /** The cell's style, or a run's own font — whichever is drawing this piece. */
  source: { underline?: string | null; strike?: boolean; underlineAccounting?: boolean } | null,
  /** The cell's inner width, which only an accounting rule spans. */
  full?: { left: number; width: number } | null,
): void {
  const underline = source?.underline ?? null;
  const strike = source?.strike ?? false;
  if (underline !== "single" && underline !== "double" && !strike) return;
  ctx.fillStyle = color;
  if (strike) {
    const thickness = metrics.strikeThickness * sizePx;
    // The measured offset is the struck line's centre.
    ctx.fillRect(left, baseline - metrics.strike * sizePx - thickness / 2, width, thickness);
  }
  if (underline !== "single" && underline !== "double") return;
  // The accounting forms draw across the whole cell and a little lower — see
  // `ACCOUNTING_DROP`.
  const accounting = source?.underlineAccounting === true && full != null;
  // The rule keeps a margin from both cell edges, wider as the font grows:
  // 3.5 px a side at 11 pt, 5.5 at 20 pt and 42 at 200 pt, which is 0.15 em
  // plus one pixel each time (`fonts-deco.xlsx`).
  const inset = ACCOUNTING_INSET * sizePx + 1;
  const ruleLeft = accounting && full ? full.left + inset : left;
  const ruleWidth = accounting && full ? Math.max(0, full.width - inset * 2) : width;
  const drop = accounting ? ACCOUNTING_DROP * sizePx : 0;
  if (underline === "single") {
    ctx.fillRect(
      ruleLeft,
      baseline + metrics.underline * sizePx + drop,
      ruleWidth,
      metrics.underlineThickness * sizePx,
    );
  } else {
    const thickness = metrics.doubleThickness * sizePx;
    ctx.fillRect(ruleLeft, baseline + metrics.double[0] * sizePx + drop, ruleWidth, thickness);
    ctx.fillRect(ruleLeft, baseline + metrics.double[1] * sizePx + drop, ruleWidth, thickness);
  }
}

/**
 * How much lower than an ordinary underline Excel draws the accounting pair,
 * in em. Measured off `CopyPicture` at 11, 20 and 200 pt in `fonts-deco.xlsx`:
 * the rule sits 0–1 px lower at body sizes and 10 px at 200 pt (0.0375 em).
 */
const ACCOUNTING_DROP = 0.0375;

/** The margin an accounting rule keeps from each cell edge, in em (and 1 px). */
const ACCOUNTING_INSET = 0.15;

/** The gap a turned cell keeps from the edge it is measured against. */
const TURN_INSET = 2;

/**
 * Text that runs down its cell instead of across it: `textRotation` +90 and
 * −90, and 255's stacked form, where the characters stand one under the next.
 *
 * Where it sits came off Excel's own PDFs rather than out of the standard,
 * which says what the angle means and nothing about placement:
 *
 * - A turned line is centred down the cell's height, and its baseline sits
 *   against the edge its descenders point at — the right for a line read
 *   bottom-to-top, the left for one read top-to-bottom. `center` moves it to
 *   the middle of the cell's width instead.
 * - A stacked column is centred in the cell, and its pitch is the font's own
 *   line box, which is what Excel stacks by: 14.2pt at 10pt Meiryo UI against
 *   16.8pt at 10pt Yu Gothic, so no single constant fits both.
 *
 * The cell clips it, the way it clips a flat cell's text.
 */
function paintTurnedText(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  box: Rect,
  text: string,
  style: CellStyle | null,
  color: string,
): void {
  const content = flatText(text);
  if (content === "") return;
  const font = cellFont(view, style);
  const metrics = lineMetrics(font, style?.sizePx ?? view.workbookFontSizePx);
  const horizontal = style?.horizontal ?? null;

  ctx.save();
  ctx.beginPath();
  ctx.rect(box.x, box.y, box.w, box.h);
  ctx.clip();
  ctx.font = font;
  ctx.fillStyle = color;
  ctx.textBaseline = "alphabetic";
  ctx.direction = style?.readingOrder === 2 ? "rtl" : "ltr";

  if (style?.stacked) {
    const chars = [...content];
    /** One character per line box, the font's own. */
    const pitch = metrics.ascent + metrics.descent;
    const height = chars.length * pitch;
    const top =
      style?.vertical === "top"
        ? box.y + TURN_INSET
        : style?.vertical === "middle"
          ? box.y + (box.h - height) / 2
          : box.y + box.h - height;
    // General is centred here: a stacked column that hugged one edge of its
    // column read as a mistake next to Excel's own.
    ctx.textAlign = horizontal === "left" ? "left" : horizontal === "right" ? "right" : "center";
    const x =
      horizontal === "left"
        ? box.x + TURN_INSET
        : horizontal === "right"
          ? box.x + box.w - TURN_INSET
          : box.x + box.w / 2;
    chars.forEach((char, index) => {
      ctx.fillText(char, x, top + metrics.ascent + index * pitch);
    });
    ctx.restore();
    return;
  }

  const angle = style?.rotation ?? 0;
  const ccw = angle > 0;
  const rad = (-angle * Math.PI) / 180;
  /**
   * A second line sits beside the first, on the far side of its baseline — and
   * before it can be laid out, the first has to know how much room the cell
   * gives it along its own direction.
   */
  const lines = layoutLines(font, content, box.h - TURN_INSET * 2, style?.wrap ?? false);
  const pitch = metrics.ascent + metrics.descent;
  const baseline =
    horizontal === "center"
      ? box.x + box.w / 2 + (metrics.ascent - metrics.descent) / 2
      : ccw
        ? box.x + box.w - TURN_INSET - metrics.descent
        : box.x + TURN_INSET + metrics.descent;
  /**
   * Only the quarter turns have a measured anchor. Excel does write other
   * angles — 45 and −45 among them — but no workbook here uses one, so rather
   * than guess at the rule those are laid out as a block centred in the cell,
   * which is where Excel's own 45° came out to within a few points and which
   * cannot leave the text hanging off an edge.
   */
  const quarter = Math.abs(angle) === 90;

  ctx.textAlign = "left";
  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index];
    if (line === "") continue;
    const length = textWidth(font, line);
    let x: number;
    let y: number;
    if (quarter) {
      // The origin is where the text starts: the bottom of a centred line read
      // upwards, its top when read downwards.
      x = ccw ? baseline - index * pitch : baseline + index * pitch;
      y =
        style?.vertical === "top"
          ? ccw
            ? box.y + TURN_INSET + length
            : box.y + TURN_INSET
          : style?.vertical === "middle"
            ? ccw
              ? box.y + box.h / 2 + length / 2
              : box.y + box.h / 2 - length / 2
            : ccw
              ? box.y + box.h - TURN_INSET
              : box.y + box.h - TURN_INSET - length;
    } else {
      // The centre of the turned line's own box, put on the cell's centre.
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      const across = (metrics.descent - metrics.ascent) / 2;
      x = box.x + box.w / 2 - (length / 2) * cos + across * sin;
      y = box.y + box.h / 2 - (length / 2) * sin - across * cos;
    }
    ctx.save();
    // Canvas turns clockwise and the pixel grid runs downwards, so a positive
    // Excel angle — a line read bottom-to-top — is a negative rotation here.
    ctx.translate(x, y);
    ctx.rotate(rad);
    ctx.fillText(line, 0, 0);
    ctx.restore();
  }
  ctx.restore();
}

/**
 * A cell's or a block's text, placed by the file's alignment, clipped to its
 * text area, and ellipsised or wrapped to fit.
 *
 * `box` is where the text may draw — for a value spilling into empty
 * neighbours it is the wider span, while the cell's own box keeps its size for
 * the fill, the border and the selection.
 */
export function paintText(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  box: Rect,
  text: string,
  style: CellStyle | null,
  kind: Cell["kind"] | undefined,
  padLeft: number,
  padRight: number,
  /** The string's coloured runs, when the file split it into any. */
  runs: RichRun[] | null,
  /** `padRight` is the room a filter header keeps for its button. */
  reserveRight = false,
  /**
   * How far right of the widened box's own centre a centred line is drawn.
   * A centred value spills both ways but stays centred on its cell, so when
   * one side is blocked the box is not symmetric — see `valueBox`.
   */
  centerShift = 0,
): void {
  if (text === "") return;
  let available = box.w - padLeft - padRight;

  /**
   * A turned cell — `textRotation` 90 or −90, or 255's stacked form — runs
   * down the cell's height rather than across it, so it is laid out and drawn
   * by its own pass. Nearly every cell in every workbook is flat; the ones that
   * are not are the narrow column headings a Japanese document writes its
   * labels in.
   */
  if (style?.stacked || (style?.rotation ?? 0) !== 0) {
    paintTurnedText(ctx, view, box, text, style, textColor(style, kind, view.theme));
    return;
  }

  if (available <= 0) return;

  const wrap = style?.wrap ?? false;
  /**
   * An unwrapped value has no breaks in it as far as Excel is concerned, so it
   * is measured, laid out and drawn without them. The runs lose the same ones,
   * which keeps every offset below pointing at the character it colours.
   */
  const content = wrap ? text : flatText(text);
  const spans =
    runs && runs.length > 0
      ? runSpans(wrap ? runs : runs.map((run) => ({ ...run, text: flatText(run.text) })))
      : null;

  const cellStack = cellFontStackFor(view, style);
  const cellPx = style?.sizePx ?? view.workbookFontSizePx;
  const cellBold = style?.bold ?? false;
  const cellItalic = style?.italic ?? false;
  /**
   * Shrink to fit scales whatever the cell draws, so the factor stands above the
   * cell's own size and every run's at once — a run that keeps its size while the
   * rest shrinks would overflow by exactly the difference.
   */
  let scale = 1;
  /**
   * The size a run is laid out at. Excel stores the base size for a
   * super/subscript run and scales it when drawing, so line heights stay the
   * base font's — this is what wrapping and alignment measure with.
   */
  const layoutPx = (span: RunSpan | null): number => (span?.font?.sizePx ?? cellPx) * scale;
  /**
   * Superscript and subscript draw at two thirds of the size they are laid out
   * at. Measured off `CopyPicture` at 11pt and 20pt: the digit's cap height is
   * 7px where the base is 11px, and 13px where it is 20px.
   */
  const vertOf = (span: RunSpan | null): "superscript" | "subscript" | null =>
    span?.font ? (span.font.vertAlign ?? null) : (style?.vertAlign ?? null);
  const drawPx = (span: RunSpan | null): number =>
    vertOf(span) ? (layoutPx(span) * 2) / 3 : layoutPx(span);
  /**
   * So far the baseline moves for such a run. Same measurement: a superscript's
   * foot sits 7px above the base line at 11pt and 13px at 20 — half the size;
   * a subscript's sits a fifth below.
   */
  const riseOf = (span: RunSpan | null): number => {
    const vert = vertOf(span);
    if (vert === "superscript") return -0.5 * layoutPx(span);
    if (vert === "subscript") return 0.2 * layoutPx(span);
    return 0;
  };
  const piecePx = (span: RunSpan | null): number => drawPx(span);
  /**
   * The font one run draws in: what its `<rPr>` states, and the cell's font for
   * everything it leaves out — including the run that has no `<rPr>` at all, and
   * which therefore takes the cell's font whole.
   */
  const pieceFont = (span: RunSpan | null): string => {
    const run = span?.font ?? null;
    if (!run) return fontString(cellStack, piecePx(null), cellBold, cellItalic);
    return fontString(
      cellFontStack(run.family ?? style?.family ?? null, view.workbookFontFamily),
      piecePx(span),
      run.bold ?? false,
      run.italic ?? false,
    );
  };
  /**
   * The width of a slice of the source, each run measured in its own font. Lines
   * are laid out and placed with this rather than with the cell's font alone: a
   * word in a larger font has to wrap where Excel wraps it and, in a centred or
   * right-aligned cell, start where Excel starts it.
   */
  const widthOf = (from: number, to: number): number => {
    if (!spans) return textWidth(pieceFont(null), content.slice(from, to));
    let total = 0;
    for (const span of spans) {
      const start = Math.max(from, span.start);
      const end = Math.min(to, span.end);
      if (end > start) total += textWidth(pieceFont(span), content.slice(start, end));
    }
    return total;
  };

  // `widthOf` is the measure the layout uses, so the font here is only the one
  // it would have used — the cell's own, before any shrink.
  const lines = layoutLines(cellFont(view, style), content, available, wrap, widthOf);
  /**
   * Shrink to fit: Excel scales the whole font down until the cell's line fits.
   * That is the one line it has, because the standard makes the setting
   * inapplicable to a cell holding several. Measured off Excel's own PDF — 14pt
   * text in an 8-character column lands at 8.52pt, 7.44, 5.64, 4.20, 2.64 as it
   * gets longer — so the factor is a plain ratio of what is needed to what is
   * there, and a second pass covers the rounding.
   */
  if (style?.shrink && lines.length === 1 && lines[0] !== "") {
    for (let pass = 0; pass < 3; pass += 1) {
      const width = widthOf(0, lines[0].length);
      if (width <= available) break;
      scale *= available / width;
    }
  }
  const sizePx = layoutPx(null);
  const font = pieceFont(null);
  // The line is the base font's even when the whole cell is superscript: the
  // stored size is the layout size, and the two-thirds scale is a drawing rule.
  const metrics = lineMetrics(fontString(cellStack, sizePx, cellBold, cellItalic), sizePx);
  const blockHeight = lines.length * metrics.lineHeight;

  const vertical = style?.vertical ?? "bottom";
  const top =
    vertical === "top"
      ? box.y
      : vertical === "middle"
        ? box.y + (box.h - blockHeight) / 2
        : box.y + box.h - blockHeight;

  const horizontal = horizontalOf(style, kind);
  /**
   * Justified text. Excel stretches a line to the cell's width by widening the
   * gaps between words — not the letters — and which lines it stretches is
   * what tells the two styles apart, measured off `justify.xlsx`:
   *
   * - `justify`: every line but the last; the last stops at its own ink.
   * - `distributed`: every line, the last one included. `justifyLastLine="0"`
   *   on a distributed cell asks for the justify behaviour instead. Excel's
   *   own files write no such attribute and stretch everything.
   * - With an `indent`, a distributed cell insets both sides by the indent,
   *   not just the left one (`justify.xlsx` row 3: 15..182 in a 3..194 cell).
   */
  const justifyAll = horizontal === "distributed";
  const justifyLast = style?.justifyLastLine !== false;
  const justifyTarget =
    justifyAll && padLeft > CELL_PAD_LEFT ? available - (padLeft - CELL_PAD_LEFT) : available;
  let innerX = box.x + padLeft;
  let x!: number;
  let align!: CanvasTextAlign;
  const place = () => {
    innerX = box.x + padLeft;
    if (horizontal === "right") {
      x = innerX + available;
      align = "right";
    } else if (horizontal === "center" || horizontal === "centerContinuous") {
      x = innerX + available / 2 + centerShift;
      align = "center";
    } else {
      x = innerX;
      align = "left";
    }
  };
  place();

  ctx.font = font;
  ctx.textAlign = align!;
  ctx.textBaseline = "alphabetic";
  // `readingOrder="2"` is a bidi base direction, not an alignment change:
  // Excel keeps a General RTL cell left-aligned and reorders its mixed runs.
  ctx.direction = style?.readingOrder === 2 ? "rtl" : "ltr";

  /**
   * Where each line's text sits in the source, and how wide its ink is.
   *
   * The lines come back in order and contiguous, so the next occurrence from
   * here is the right one — a wrapped break is a prefix of what it cut, and the
   * whitespace the layout trimmed off a line's end is simply skipped over. The
   * offsets are needed before anything is drawn, because a line wider than the
   * cell is what decides whether the whole block has to be clipped.
   */
  const lineStarts: number[] = [];
  const lineWidths: number[] = [];
  let cursor = 0;
  for (const source of lines) {
    const start = source === "" ? cursor : Math.max(cursor, content.indexOf(source, cursor));
    cursor = start + source.length;
    lineStarts.push(start);
    lineWidths.push(source === "" ? 0 : widthOf(start, cursor));
  }

  /**
   * Excel clips a value with no room left at the edge of the room it does have —
   * it does not mark the cut with an ellipsis. The clip is only set up when
   * something actually overflows: `clip()` is not cheap and this runs for every
   * cell on screen.
   */
  // A filter header keeps room for its button, but a narrow column cannot have
  // both: Excel keeps the value and lets the button sit over it. Cutting the
  // value down to the strip left of the button showed a sliver of it.
  if (reserveRight && lineWidths.some((width) => width > available)) {
    available = box.w - padLeft - CELL_PAD_RIGHT;
    place();
    ctx.textAlign = align!;
  }

  const tooWide = wrap ? false : lineWidths.some((width) => width > available);
  const needsClip = blockHeight > box.h || tooWide;
  if (needsClip) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(innerX, box.y, available, box.h);
    ctx.clip();
  }

  // CSS centres the leading, so the baseline sits below the half-leading.
  const halfLeading = (metrics.lineHeight - (metrics.ascent + metrics.descent)) / 2;
  const base = textColor(style, kind, view.theme);
  /**
   * What a run draws in when its `<rPr>` says everything but the colour.
   * Excel does not take the cell's colour there: a red cell holding a run
   * that only restates its font draws that run in the automatic ink, where
   * a run with no `<rPr>` at all takes the cell's colour whole.
   */
  const defaultInk = textColor(null, kind, view.theme);
  const spanInk = (span: RunSpan | null): string => span?.color ?? (span?.font ? defaultInk : base);
  const cellDecoration = decorationFor(cellFontFamily(view, style));

  for (let i = 0; i < lines.length; i += 1) {
    const source = lines[i];
    if (source === "") continue;
    const start = lineStarts[i];
    const baseline = top + i * metrics.lineHeight + halfLeading + metrics.ascent;

    /**
     * The line's own ink — where it starts and how far it reaches — which is
     * what an underline and a strike span, not the cell.
     */
    const width = lineWidths[i];
    const left = align === "right" ? x - width : align === "center" ? x - width / 2 : x;

    if (!spans) {
      const drawBaseline = baseline + riseOf(null);
      ctx.fillStyle = base;
      // A justified line is drawn word by word: the extra width goes into the
      // gaps, so a single `fillText` cannot produce it.
      const stretches =
        (horizontal === "justify" || justifyAll) &&
        (i < lines.length - 1 || (justifyAll && justifyLast));
      if (stretches && width < justifyTarget - 0.5) {
        const words = source.trim().split(/\s+/);
        // Latin text is spread at its word gaps, which is what `justify.xlsx`
        // showed; text with no spaces — nearly every Japanese line — is spread
        // between characters instead, the way Excel's 均等割り付け reads.
        const parts = words.length > 1 ? words : Array.from(source.trim());
        if (parts.length > 1) {
          const partWidths = parts.map((part) => textWidth(font, part));
          const inkTotal = partWidths.reduce((sum, part) => sum + part, 0);
          const gap = (justifyTarget - inkTotal) / (parts.length - 1);
          ctx.textAlign = "left";
          let at = innerX;
          for (let k = 0; k < parts.length; k += 1) {
            ctx.fillText(parts[k], at, drawBaseline);
            at += partWidths[k] + gap;
          }
          paintDecoration(
            ctx,
            cellDecoration,
            innerX,
            justifyTarget,
            drawBaseline,
            piecePx(null),
            base,
            style,
            { left: innerX, width: available },
          );
          continue;
        }
      }
      ctx.fillText(source, x, drawBaseline);
      paintDecoration(ctx, cellDecoration, left, width, drawBaseline, piecePx(null), base, style, {
        left: innerX,
        width: available,
      });
      continue;
    }

    /**
     * A line with runs is drawn piece by piece, from its own left edge — the
     * alignment positions the line, the runs only colour and set the font of
     * their own part. Each piece draws its own underline and strike, so a run
     * turned plain inside an underlined cell loses the line under itself only.
     */
    ctx.textAlign = "left";
    let at = left;
    for (const span of spans) {
      const from = Math.max(start, span.start);
      const to = Math.min(start + source.length, span.end);
      if (to <= from) continue;
      const piece = content.slice(from, to);
      const runFont = pieceFont(span);
      const pieceWidth = textWidth(runFont, piece);
      const runBaseline = baseline + riseOf(span);
      ctx.font = runFont;
      ctx.fillStyle = spanInk(span);
      ctx.fillText(piece, at, runBaseline);
      paintDecoration(
        ctx,
        decorationFor(span.font?.family ?? style?.family ?? null),
        at,
        pieceWidth,
        runBaseline,
        piecePx(span),
        spanInk(span),
        span.font ? span.font : style,
      );
      at += pieceWidth;
    }
    ctx.font = font;
    ctx.textAlign = align;
  }

  if (needsClip) ctx.restore();
}
