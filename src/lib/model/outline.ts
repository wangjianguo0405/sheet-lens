import type { OutlineCol, OutlineData, OutlineRow } from "@/lib/data/excel";
import type { Rect } from "@/lib/core/geometry";
import type { Freeze } from "@/lib/core/gridSplit";
import { COL_HEADER_H, spanAt, type Metrics } from "@/lib/core/gridMetrics";

/**
 * The groups the reader added or took away from the ribbon.
 *
 * A viewer has nowhere to write Excel's `outlineLevel`, so these are kept
 * beside the file's own outline instead: the grid rebuilds the bands from the
 * two together, and closing the tab is what forgets the reader's half.
 */
export interface SessionOutline {
  added: { rows: [number, number][]; cols: [number, number][] };
  removed: { rows: [number, number][]; cols: [number, number][] };
}

/** Runs of consecutive columns sharing a level, from a column -> facts map. */
function colRuns(levels: Map<number, { level: number; collapsed: boolean }>): OutlineCol[] {
  const lines = [...levels.entries()]
    .filter(([, facts]) => facts.level > 0 || facts.collapsed)
    .sort(([a], [b]) => a - b);
  const runs: OutlineCol[] = [];
  for (const [col, facts] of lines) {
    const last = runs[runs.length - 1];
    if (
      last &&
      last.to === col - 1 &&
      last.level === facts.level &&
      last.collapsed === facts.collapsed
    ) {
      last.to = col;
      continue;
    }
    runs.push({ from: col, to: col, level: facts.level, collapsed: facts.collapsed });
  }
  return runs;
}

/**
 * The outline in force: the file's groups with the reader's additions and
 * removals laid over them. A removal wins over the file, and an addition wins
 * over a removal in the same place — pressing Group after Ungroup is meant to
 * put the group back.
 */
export function withSessionOutline(
  base: OutlineData | null | undefined,
  session: SessionOutline | null | undefined,
): OutlineData | null {
  if (!base && !session) return null;

  const rowFacts = new Map<number, { level: number; collapsed: boolean }>();
  for (const row of base?.rows ?? []) {
    rowFacts.set(row.row, { level: row.level, collapsed: row.collapsed });
  }
  const colFacts = new Map<number, { level: number; collapsed: boolean }>();
  for (const run of base?.cols ?? []) {
    for (let col = run.from; col <= run.to; col += 1) {
      colFacts.set(col, { level: run.level, collapsed: run.collapsed });
    }
  }

  const setRange = (
    facts: Map<number, { level: number; collapsed: boolean }>,
    [from, to]: [number, number],
    apply: (current: { level: number; collapsed: boolean }) => {
      level: number;
      collapsed: boolean;
    },
  ) => {
    for (let line = Math.min(from, to); line <= Math.max(from, to); line += 1) {
      const current = facts.get(line) ?? { level: 0, collapsed: false };
      const next = apply(current);
      // A line that has just left every group carries nothing worth keeping.
      if (next.level <= 0 && !next.collapsed) facts.delete(line);
      else facts.set(line, next);
    }
  };

  for (const range of session?.removed.rows ?? []) {
    setRange(rowFacts, range, () => ({ level: 0, collapsed: false }));
  }
  for (const range of session?.removed.cols ?? []) {
    setRange(colFacts, range, () => ({ level: 0, collapsed: false }));
  }
  for (const range of session?.added.rows ?? []) {
    setRange(rowFacts, range, (current) => ({
      level: Math.max(current.level, 1),
      collapsed: current.collapsed,
    }));
  }
  for (const range of session?.added.cols ?? []) {
    setRange(colFacts, range, (current) => ({
      level: Math.max(current.level, 1),
      collapsed: current.collapsed,
    }));
  }

  const rows: OutlineRow[] = [...rowFacts.entries()]
    .sort(([a], [b]) => a - b)
    .map(([row, facts]) => ({ row, level: facts.level, collapsed: facts.collapsed }));
  const cols = colRuns(colFacts);

  if (rows.length === 0 && cols.length === 0) return null;
  return {
    rows,
    cols,
    summaryBelow: base?.summaryBelow ?? true,
    summaryRight: base?.summaryRight ?? true,
  };
}

/**
 * Excel's outline (Data > Group), turned from the levels the file records into
 * the brackets and buttons the grid draws.
 *
 * The file does not write a group as a range. Every *detail* line carries
 * `outlineLevel`, and the line beside the group — its summary — carries
 * `collapsed="1"` while the group is closed. So a group is the maximal run of
 * consecutive lines whose level reaches `L`, and its summary is the line just
 * outside that run, below by default and above when `<outlinePr summaryBelow>`
 * says so.
 *
 * The chrome is view decoration: `CopyPicture` and the PDF do not contain it,
 * so every number here was measured off Excel's own window at 100% zoom:
 *
 * - The gutter holds one 16px strip per level, plus one strip for "no level",
 *   with 2px before the first and 2px after the last.
 * - A bracket is a 1px `#ABABAB` line down the middle of its strip, with a
 *   4px cap at the end away from the summary.
 * - The +/- button is 16x16, 1px `#828790` border, `#E4E4E4` face, a
 *   `#646464` glyph, and sits on the summary line.
 */
export interface OutlineGroup {
  /** 1-based, as `<row outlineLevel>` writes it. */
  level: number;
  /** First and last detail line (inclusive). */
  from: number;
  to: number;
  /** The line carrying the button — outside the detail run. */
  summary: number;
}

export interface LineOutline {
  groups: OutlineGroup[];
  /** Line -> level, for the level buttons and for the dots. */
  levels: Map<number, number>;
  /** How many strips the gutter needs: the deepest level, plus one. */
  strips: number;
  /** Whether a group's summary line comes after its detail (below / right). */
  summaryAfter: boolean;
}

/** A press on Excel's outline chrome: a group's button or a corner level. */
export type OutlineAction =
  | { kind: "rowGroup"; group: OutlineGroup }
  | { kind: "colGroup"; group: OutlineGroup }
  | { kind: "rowLevel"; level: number }
  | { kind: "colLevel"; level: number };

export const OUTLINE_STRIP_W = 16;
export const OUTLINE_PAD = 2;
export const OUTLINE_TAIL = 2;
/** The line Excel draws, measured 1px at 100%. */
export const OUTLINE_LINE_W = 1;
/** Length of the bracket's end cap, toward the numbers. */
export const OUTLINE_CAP = 4;
/** The +/- and level buttons; they tile their strip. */
export const OUTLINE_BUTTON = 16;

/** The +/- square on a group's summary line, centred in its strip. */
export function groupButtonBox(
  strip: number,
  lineStart: number,
  lineSize: number,
  vertical: boolean,
): Rect {
  const size = Math.min(OUTLINE_BUTTON, Math.max(0, lineSize));
  const offset = (OUTLINE_STRIP_W - size) / 2;
  if (vertical) {
    return {
      x: lineStart + (lineSize - size) / 2,
      y: stripStart(strip) + offset,
      w: size,
      h: size,
    };
  }
  return {
    x: stripStart(strip) + offset,
    y: lineStart + (lineSize - size) / 2,
    w: size,
    h: size,
  };
}

export const OUTLINE_LINE_COLOR = "#ABABAB";
export const OUTLINE_BUTTON_BORDER = "#828790";
export const OUTLINE_BUTTON_FACE = "#E4E4E4";
export const OUTLINE_BUTTON_INK = "#646464";

/** The room the gutter takes beside the row numbers or column letters. */
export function outlineGutter(strips: number): number {
  return strips <= 0 ? 0 : OUTLINE_PAD + strips * OUTLINE_STRIP_W + OUTLINE_TAIL;
}

/** Left edge of strip `index` (0-based), within the gutter. */
export function stripStart(index: number): number {
  return OUTLINE_PAD + index * OUTLINE_STRIP_W;
}

/** Left edge of the line itself: 1px, a shade left of the strip's centre. */
export function stripLine(index: number): number {
  return OUTLINE_PAD + 5 + index * OUTLINE_STRIP_W;
}

/**
 * The corner's level buttons, horizontal (rows) or vertical (columns).
 *
 * Excel centres the little cluster: the row buttons sit mid-height in the
 * column-letter band, and the column buttons mid-width over the row numbers,
 * with the same margin on both sides. When the sheet groups rows too, the
 * cluster moves right of the row gutter (a capture of a sheet with both shows
 * the columns' buttons at 55–78 of an 81px corner); a cluster wider than the
 * header band overflows evenly on both sides.
 */
export function rowLevelButtonRect(index: number, colGutter: number): Rect {
  return {
    x: stripStart(index),
    y: colGutter + Math.round((COL_HEADER_H - OUTLINE_BUTTON) / 2),
    w: OUTLINE_BUTTON,
    h: OUTLINE_BUTTON,
  };
}

export function colLevelButtonRect(index: number, rowGutter: number, rowHeaderW: number): Rect {
  // They stack down one column, so it is one button's width being centred,
  // not the run of strips.
  return {
    x: rowGutter + Math.round((rowHeaderW - OUTLINE_BUTTON) / 2),
    y: stripStart(index),
    w: OUTLINE_BUTTON,
    h: OUTLINE_BUTTON,
  };
}

/**
 * Groups from the file's level facts.
 *
 * A level-2 group inside a level-1 group is found the same way as any other:
 * the level-1 run is every line at level >= 1, and the level-2 run the lines
 * inside it at level >= 2.
 */
export function buildLineOutline(
  facts: { line: number; level: number }[],
  summaryAfter: boolean,
): LineOutline {
  const levels = new Map<number, number>();
  for (const fact of facts) {
    if (fact.level > 0) levels.set(fact.line, fact.level);
  }
  let maxLevel = 0;
  for (const level of levels.values()) maxLevel = Math.max(maxLevel, level);
  const groups: OutlineGroup[] = [];
  if (maxLevel > 0) {
    const lines = Array.from(levels.entries())
      .filter(([, level]) => level >= 1)
      .sort((a, b) => a[0] - b[0]);
    for (let level = 1; level <= maxLevel; level += 1) {
      let from = -1;
      let to = -1;
      const close = () => {
        if (from < 0) return;
        groups.push({
          level,
          from,
          to,
          summary: summaryAfter ? to + 1 : from - 1,
        });
        from = -1;
      };
      for (const [line, own] of lines) {
        if (own < level) {
          close();
          continue;
        }
        if (from < 0) from = line;
        else if (line !== to + 1) {
          close();
          from = line;
        }
        to = line;
      }
      close();
    }
  }
  return {
    groups,
    levels,
    strips: maxLevel > 0 ? maxLevel + 1 : 0,
    summaryAfter,
  };
}

export function rowOutline(outline: { rows: OutlineRow[]; summaryBelow: boolean }): LineOutline {
  return buildLineOutline(
    outline.rows.map((entry) => ({ line: entry.row, level: entry.level })),
    outline.summaryBelow,
  );
}

export function colOutline(outline: { cols: OutlineCol[]; summaryRight: boolean }): LineOutline {
  const facts: { line: number; level: number }[] = [];
  for (const run of outline.cols) {
    for (let col = run.from; col <= run.to; col += 1) {
      facts.push({ line: col, level: run.level });
    }
  }
  return buildLineOutline(facts, outline.summaryRight);
}

/**
 * Whether a group is shown open. The file's `collapsed` flag is the saved
 * answer, but the reader can open and close a group without writing anything
 * back, so the line's own visibility is what decides: a group is open as soon
 * as any of its detail lines is on screen.
 */
export function groupOpen(
  group: OutlineGroup,
  hidden: Set<number>,
  displayOf: (line: number) => number,
): boolean {
  for (let line = group.from; line <= group.to; line += 1) {
    if (!hidden.has(line) && displayOf(line) >= 0) return true;
  }
  return false;
}

/** The detail lines a click on the group's button changes. */
export function groupToggleLines(
  group: OutlineGroup,
  levelOf: (line: number) => number,
  open: boolean,
): number[] {
  const lines: number[] = [];
  for (let line = group.from; line <= group.to; line += 1) {
    const level = levelOf(line);
    // Closing takes the whole run, nested lines included. Opening shows only
    // the group's own level and leaves anything deeper as it was — a nested
    // group stays closed, which is what Excel does when it opens an outer
    // group whose inner one was closed.
    if (open ? level >= group.level : level === group.level) lines.push(line);
  }
  return lines;
}

/** The sheet's outline bands and metrics a press is read against. */
export interface OutlineHitState {
  zoom: number;
  headerW: number;
  headerH: number;
  rowHeaderW: number;
  colGutter: number;
  rowGutter: number;
  freeze: Freeze;
  outlineRows: LineOutline | null;
  outlineCols: LineOutline | null;
  hiddenRows: ReadonlySet<number>;
  hiddenCols: ReadonlySet<number>;
  displayOfRow: (row: number) => number;
  rows: Metrics;
  cols: Metrics;
}

/**
 * What the outline chrome under a point does when pressed: a group's +/-, or
 * one of the corner buttons that opens every group to a levelement. Null for
 * everything else, so the press falls through to the usual selection.
 */
export function outlineActionAt(
  element: HTMLElement,
  state: OutlineHitState,
  clientX: number,
  clientY: number,
): OutlineAction | null {
  const z = state.zoom;
  const rect = element.getBoundingClientRect();
  const px = clientX - rect.left;
  const py = clientY - rect.top;
  if (px < 0 || py < 0 || px >= element.clientWidth || py >= element.clientHeight) return null;
  const top = state.headerH * z;
  const left = state.headerW * z;

  // The level buttons share the corner: rows along its bottom, columns up
  // its right side, exactly as they were measured off Excel's window.
  if (px < left && py < top) {
    for (let index = 0; state.outlineRows && index < state.outlineRows.strips; index += 1) {
      const box = rowLevelButtonRect(index, state.colGutter);
      if (
        px >= box.x * z &&
        px < (box.x + box.w) * z &&
        py >= box.y * z &&
        py < (box.y + box.h) * z
      ) {
        return { kind: "rowLevel", level: index };
      }
    }
    for (let index = 0; state.outlineCols && index < state.outlineCols.strips; index += 1) {
      const box = colLevelButtonRect(index, state.rowGutter, state.rowHeaderW);
      if (
        px >= box.x * z &&
        px < (box.x + box.w) * z &&
        py >= box.y * z &&
        py < (box.y + box.h) * z
      ) {
        return { kind: "colLevel", level: index };
      }
    }
    return null;
  }

  if (state.outlineRows && px < (state.headerW - state.rowHeaderW) * z && py >= top) {
    for (const group of state.outlineRows.groups) {
      if (state.hiddenRows.has(group.summary)) continue;
      const display = state.displayOfRow(group.summary);
      if (display < 0) continue;
      const box = groupButtonBox(
        group.level - 1,
        state.rows.offsets[display],
        spanAt(state.rows.offsets, display),
        false,
      );
      const x = box.x * z;
      const y = (state.headerH + box.y) * z - (display < state.freeze.rows ? 0 : element.scrollTop);
      if (px >= x && px < x + box.w * z && py >= y && py < y + box.h * z) {
        return { kind: "rowGroup", group };
      }
    }
  }

  if (state.outlineCols && py < (state.headerH - COL_HEADER_H) * z && px >= left) {
    for (const group of state.outlineCols.groups) {
      if (state.hiddenCols.has(group.summary)) continue;
      const box = groupButtonBox(
        group.level - 1,
        state.cols.offsets[group.summary],
        spanAt(state.cols.offsets, group.summary),
        true,
      );
      const x =
        (state.headerW + box.x) * z - (group.summary < state.freeze.cols ? 0 : element.scrollLeft);
      const y = box.y * z;
      if (px >= x && px < x + box.w * z && py >= y && py < y + box.h * z) {
        return { kind: "colGroup", group };
      }
    }
  }
  return null;
}
