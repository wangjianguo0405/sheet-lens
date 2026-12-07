import type { BorderEdge, CellStyle, MergeRect, RichRun } from "@/lib/data/excel";

/** One cell of a copied row, by its column on the sheet. */
export interface HtmlCell {
  col: number;
  text: string;
}

/** One row of the copied set, by its number on the sheet. */
export interface HtmlRow {
  row: number;
  cells: HtmlCell[];
}

export interface CopyHtmlOptions {
  rows: HtmlRow[];
  styleAt: (row: number, col: number) => CellStyle | null;
  mergeAt: (row: number, col: number) => MergeRect | null;
  /** A cell's own text runs, when the file formats part of its text. */
  runsAt: (row: number, col: number) => RichRun[] | null;
  /** The workbook's own font, for cells that state none. */
  defaultFamily: string | null;
  defaultSizePx: number;
}

/** The CSS border style closest to each of Excel's thirteen line styles. */
const BORDER_STYLE: Record<string, string> = {
  solid: "solid",
  double: "double",
  hair: "solid",
  dotted: "dotted",
  dashed: "dashed",
  dashDot: "dashed",
  dashDotDot: "dashed",
  slantDashDot: "dashed",
  mediumDashed: "dashed",
  mediumDashDot: "dashed",
  mediumDashDotDot: "dashed",
};

function escapes(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/**
 * Pixels to points, to a hundredth — the parser's px arithmetic would
 * otherwise paste into Excel as 11.0025pt fonts.
 */
function points(px: number): number {
  return Math.round(px * 75) / 100;
}

function borderCss(edge: BorderEdge): string {
  // The renderer keeps widths in pixels; CSS here is in points, as Excel's own
  // clipboard HTML writes them.
  const width = Math.max(0.5, points(edge.width));
  return `${width}pt ${BORDER_STYLE[edge.line] ?? "solid"} ${edge.color ?? "#000000"}`;
}

/**
 * One cell's inline CSS, from the style the grid draws it with — file styles
 * and the ribbon's session edits alike. Excel's HTML paste maps these back to
 * cell formatting; what it cannot carry (number formats, hatch patterns,
 * rotation) comes back as the plain value in the cell's general look.
 */
function cellCss(
  style: CellStyle | null,
  defaultFamily: string | null,
  defaultSizePx: number,
  multiline: boolean,
): string {
  const parts: string[] = [];
  const family = style?.family ?? defaultFamily ?? "Arial";
  parts.push(`font-family:'${family.replace(/'/g, "")}', monospace`);
  parts.push(`font-size:${points(style?.sizePx ?? defaultSizePx)}pt`);
  parts.push(`font-weight:${style?.bold ? 700 : 400}`);
  if (style?.italic) parts.push("font-style:italic");
  const decoration: string[] = [];
  if (style?.underline) decoration.push("underline");
  if (style?.strike) decoration.push("line-through");
  if (decoration.length > 0) parts.push(`text-decoration:${decoration.join(" ")}`);
  if (style?.color) parts.push(`color:${style.color}`);
  // A hatched cell's ground is the closest a flat fill can come to the pattern.
  const background = style?.fill ?? style?.pattern?.bg;
  if (background) parts.push(`background-color:${background}`);
  switch (style?.horizontal) {
    case "left":
    case "right":
      parts.push(`text-align:${style.horizontal}`);
      break;
    case "center":
    case "centerContinuous":
      parts.push("text-align:center");
      break;
    case "justify":
    case "distributed":
      parts.push("text-align:justify");
      break;
  }
  // Excel's own cells sit on the bottom by default, and HTML's is the middle.
  parts.push(`vertical-align:${style?.vertical ?? "bottom"}`);
  parts.push(style?.wrap || multiline ? "white-space:normal" : "white-space:nowrap");
  const border = style?.border;
  if (border) {
    for (const side of ["top", "right", "bottom", "left"] as const) {
      const edge = border[side];
      if (edge) parts.push(`border-${side}:${borderCss(edge)}`);
    }
  }
  return parts.join(";");
}

/**
 * One rich run's inline CSS. A run with no `<rPr>` takes the cell's font whole
 * and only states a colour; one that has an `<rPr>` is what it says — bold,
 * italic, underline and strike missing from it mean off, while family and size
 * fall back to the cell's. Its colour when the rPr omits one is Excel's
 * automatic ink, which is black on paper even when the grid draws it in the
 * dark theme's colour.
 */
function runCss(
  run: RichRun,
  style: CellStyle | null,
  defaultFamily: string | null,
  defaultSizePx: number,
): string {
  const font = run.font ?? null;
  if (!font) return run.color ? `color:${run.color}` : "";
  const parts: string[] = [];
  const family = font.family ?? style?.family ?? defaultFamily ?? "Arial";
  parts.push(`font-family:'${family.replace(/'/g, "")}', monospace`);
  parts.push(`font-size:${points(font.sizePx ?? style?.sizePx ?? defaultSizePx)}pt`);
  parts.push(`font-weight:${font.bold ? 700 : 400}`);
  parts.push(`font-style:${font.italic ? "italic" : "normal"}`);
  const decoration: string[] = [];
  if (font.underline && font.underline !== "none") decoration.push("underline");
  if (font.strike) decoration.push("line-through");
  if (decoration.length > 0) parts.push(`text-decoration:${decoration.join(" ")}`);
  parts.push(`color:${run.color ?? "#000000"}`);
  return parts.join(";");
}

/** A cell's content as HTML: its own runs when it has any, else its text. */
function runsHtml(
  text: string,
  runs: RichRun[] | null,
  style: CellStyle | null,
  defaultFamily: string | null,
  defaultSizePx: number,
): string {
  const pieces = runs && runs.length > 0 ? runs : null;
  if (!pieces) {
    const wrap = style?.vertAlign ?? null;
    const body = escapes(text).replace(/\n/g, "<br style='mso-data-placement:same-cell'>");
    if (wrap === "superscript") return `<sup>${body}</sup>`;
    if (wrap === "subscript") return `<sub>${body}</sub>`;
    return body;
  }
  return pieces
    .map((run) => {
      let piece = escapes(run.text).replace(/\n/g, "<br style='mso-data-placement:same-cell'>");
      const vert = run.font ? (run.font.vertAlign ?? null) : (style?.vertAlign ?? null);
      if (vert === "superscript") piece = `<sup>${piece}</sup>`;
      else if (vert === "subscript") piece = `<sub>${piece}</sub>`;
      const css = runCss(run, style, defaultFamily, defaultSizePx);
      return css ? `<span style="${css}">${piece}</span>` : piece;
    })
    .join("");
}

/**
 * The copied cells as the HTML flavor of the clipboard, in Excel's own table
 * shape: one row per copied row, one cell per copied column, and a merged
 * region turned back into `colspan`/`rowspan` when the copy carries the whole
 * of it. A region a hidden row or column cuts through is left as plain cells,
 * which is what Excel's visible-cells copy does with it too.
 *
 * Cell text is escaped before it goes in, so a value that reads like markup is
 * pasted as that value; a cell the file split into runs keeps them as styled
 * spans, superscript and subscript included.
 */
export function copyHtml({
  rows,
  styleAt,
  mergeAt,
  runsAt,
  defaultFamily,
  defaultSizePx,
}: CopyHtmlOptions): string {
  const rowIndex = new Map<number, number>();
  rows.forEach((row, index) => rowIndex.set(row.row, index));
  const columns = rows.map((row) => new Set(row.cells.map((cell) => cell.col)));

  /** Whether the copy carries the merge whole, rows and columns on end. */
  const fits = (merge: MergeRect): boolean => {
    for (let i = 0; i < merge.rows; i += 1) {
      const index = rowIndex.get(merge.row + i);
      if (index === undefined) return false;
      if (i > 0 && index !== rowIndex.get(merge.row + i - 1)! + 1) return false;
    }
    for (let i = 0; i < merge.rows; i += 1) {
      const present = columns[rowIndex.get(merge.row + i)!];
      for (let col = merge.col; col < merge.col + merge.cols; col += 1) {
        if (!present.has(col)) return false;
      }
    }
    return true;
  };

  const covered = new Set<string>();
  const out: string[] = [];
  for (const row of rows) {
    out.push("<tr>");
    for (const cell of row.cells) {
      if (covered.has(`${row.row}:${cell.col}`)) continue;
      const merge = mergeAt(row.row, cell.col);
      let span = "";
      if (merge && merge.row === row.row && merge.col === cell.col && fits(merge)) {
        if (merge.cols > 1) span += ` colspan=${merge.cols}`;
        if (merge.rows > 1) span += ` rowspan=${merge.rows}`;
        for (let r = merge.row; r < merge.row + merge.rows; r += 1) {
          for (let c = merge.col; c < merge.col + merge.cols; c += 1) {
            if (r !== merge.row || c !== merge.col) covered.add(`${r}:${c}`);
          }
        }
      }
      const style = styleAt(row.row, cell.col);
      const multiline = cell.text.includes("\n");
      const content = runsHtml(
        cell.text,
        runsAt(row.row, cell.col),
        style,
        defaultFamily,
        defaultSizePx,
      );
      out.push(
        `<td${span} style="${cellCss(style, defaultFamily, defaultSizePx, multiline)}">${content}</td>`,
      );
    }
    out.push("</tr>");
  }
  return `<table border=0 cellpadding=0 cellspacing=0 style="border-collapse:collapse">${out.join("")}</table>`;
}
