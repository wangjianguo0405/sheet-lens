export function columnLabel(index: number): string {
  let n = index + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function columnIndex(label: string): number {
  let n = 0;
  for (const ch of label.toUpperCase()) {
    const v = ch.charCodeAt(0) - 64;
    if (v < 1 || v > 26) return -1;
    n = n * 26 + v;
  }
  return n - 1;
}

export function cellRef(row: number, col: number): string {
  return `${columnLabel(col)}${row + 1}`;
}

/** Accepts `G408`, `$G$408` and `Sheet1!G408` (the sheet part is ignored). */
export function parseRef(input: string): { row: number; col: number } | null {
  const target = input.includes("!") ? input.slice(input.lastIndexOf("!") + 1) : input;
  const match = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(target.trim());
  if (!match) return null;
  const col = columnIndex(match[1]);
  if (col < 0 || col >= MAX_COL) return null;
  const row = Number(match[2]) - 1;
  if (row < 0 || row >= MAX_ROW) return null;
  return { row, col };
}

/** The last row and column of a sheet, which a typed reference cannot pass. */
const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;

/**
 * A reference as it was typed: a cell or a block of them, a run of whole rows,
 * or a run of whole columns, and the sheet it named if it named one.
 */
type Ref =
  | { kind: "cell"; row: number; col: number }
  | { kind: "range"; from: { row: number; col: number }; to: { row: number; col: number } }
  | { kind: "rows"; row: number; rows: number }
  | { kind: "columns"; col: number; cols: number };

export type Target = Ref & { sheet: string | null };

/**
 * Reads a typed reference for the name box and for Go To, which take the same
 * thing Excel's do: `G408`, `A1:C5`, `Sheet1!G408`, `'My Sheet'!G408`, and the
 * names Excel gives a whole row or column — `282`, `5:6`, `D`, `B:D` (the Name
 * Box turns a bare row or column number into that row's or column's run).
 *
 * The sheet name comes back as it was written and no further: matching it
 * against the workbook is the caller's, since only the caller knows whether a
 * name that is not there is an error to report or nothing to do.
 */
export function parseTarget(input: string): Target | null {
  const trimmed = input.trim();
  if (!trimmed) return null;
  const bang = trimmed.lastIndexOf("!");
  const sheet = bang >= 0 ? trimmed.slice(0, bang).replace(/^'|'$/g, "").trim() : "";
  const ref = (bang >= 0 ? trimmed.slice(bang + 1) : trimmed).trim();
  const at = (target: Ref): Target => ({ ...target, sheet: sheet || null });

  const cell = parseRef(ref);
  if (cell) return at({ kind: "cell", ...cell });

  // A block reads as two cell references either side of a colon; the corners
  // stay as typed, since Excel keeps the first one as the active cell.
  const colon = ref.indexOf(":");
  if (colon >= 0) {
    const from = parseRef(ref.slice(0, colon));
    const to = parseRef(ref.slice(colon + 1));
    if (from && to) return at({ kind: "range", from, to });
  }

  let match = /^(\d+)$/.exec(ref);
  if (match) {
    const row = Number(match[1]) - 1;
    if (row < 0 || row >= MAX_ROW) return null;
    return at({ kind: "rows", row, rows: 1 });
  }
  match = /^(\d+):(\d+)$/.exec(ref);
  if (match) {
    const from = Number(match[1]) - 1;
    const to = Number(match[2]) - 1;
    if (from < 0 || to < 0 || from >= MAX_ROW || to >= MAX_ROW) return null;
    return at({ kind: "rows", row: Math.min(from, to), rows: Math.abs(from - to) + 1 });
  }
  match = /^([A-Za-z]{1,3})$/.exec(ref);
  if (match) {
    const col = columnIndex(match[1]);
    if (col < 0 || col >= MAX_COL) return null;
    return at({ kind: "columns", col, cols: 1 });
  }
  match = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(ref);
  if (match) {
    const from = columnIndex(match[1]);
    const to = columnIndex(match[2]);
    if (from < 0 || to < 0 || from >= MAX_COL || to >= MAX_COL) return null;
    return at({ kind: "columns", col: Math.min(from, to), cols: Math.abs(from - to) + 1 });
  }
  return null;
}
