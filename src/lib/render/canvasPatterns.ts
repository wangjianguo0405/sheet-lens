import type { CellPattern } from "@/lib/data/excel";
import type { GridView } from "@/lib/render/gridView";
import { bumpFillCount, originX, originY } from "@/lib/render/paintPrimitives";

/**
 * Excel's 18 hatch patterns as 8×8 masks, measured off a 1:1 `CopyPicture` of
 * every pattern in `fills.xlsx`: `#` is the hatch colour, `.` the ground.
 *
 * The tile belongs to the sheet's coordinate space, not the cell's: two cells
 * carrying the same pattern 19 rows apart line up exactly when their distance
 * is taken modulo 8, so a hatched band runs unbroken across cell edges — as it
 * does in Excel, whose brush origin is the sheet.
 */
const PATTERN_TILES: Record<string, string[]> = {
  lightGray: [
    "#...#...",
    "..#...#.",
    "#...#...",
    "..#...#.",
    "#...#...",
    "..#...#.",
    "#...#...",
    "..#...#.",
  ],
  mediumGray: [
    "#.#.#.#.",
    ".#.#.#.#",
    "#.#.#.#.",
    ".#.#.#.#",
    "#.#.#.#.",
    ".#.#.#.#",
    "#.#.#.#.",
    ".#.#.#.#",
  ],
  darkGray: [
    "###.###.",
    "#.###.##",
    "###.###.",
    "#.###.##",
    "###.###.",
    "#.###.##",
    "###.###.",
    "#.###.##",
  ],
  gray125: [
    "#...#...",
    "........",
    "..#...#.",
    "........",
    "#...#...",
    "........",
    "..#...#.",
    "........",
  ],
  gray0625: [
    "#.......",
    "........",
    "....#...",
    "........",
    "#.......",
    "........",
    "....#...",
    "........",
  ],
  darkHorizontal: [
    "########",
    "########",
    "........",
    "........",
    "########",
    "########",
    "........",
    "........",
  ],
  darkVertical: [
    "##..##..",
    "##..##..",
    "##..##..",
    "##..##..",
    "##..##..",
    "##..##..",
    "##..##..",
    "##..##..",
  ],
  darkDown: [
    "##..##..",
    ".##..##.",
    "..##..##",
    "#..##..#",
    "##..##..",
    ".##..##.",
    "..##..##",
    "#..##..#",
  ],
  darkUp: [
    "..##..##",
    ".##..##.",
    "##..##..",
    "#..##..#",
    "..##..##",
    ".##..##.",
    "##..##..",
    "#..##..#",
  ],
  lightGrid: [
    "########",
    "#...#...",
    "#...#...",
    "#...#...",
    "########",
    "#...#...",
    "#...#...",
    "#...#...",
  ],
  lightTrellis: [
    "#...#...",
    ".#.#.#.#",
    "..#...#.",
    ".#.#.#.#",
    "#...#...",
    ".#.#.#.#",
    "..#...#.",
    ".#.#.#.#",
  ],
  darkTrellis: [
    "########",
    ".##..##.",
    "########",
    "#..##..#",
    "########",
    ".##..##.",
    "########",
    "#..##..#",
  ],
  darkGrid: [
    "#..##..#",
    ".##..##.",
    ".##..##.",
    "#..##..#",
    "#..##..#",
    ".##..##.",
    ".##..##.",
    "#..##..#",
  ],
  lightHorizontal: [
    "########",
    "........",
    "........",
    "........",
    "########",
    "........",
    "........",
    "........",
  ],
  lightVertical: [
    "#...#...",
    "#...#...",
    "#...#...",
    "#...#...",
    "#...#...",
    "#...#...",
    "#...#...",
    "#...#...",
  ],
  lightDown: [
    "#...#...",
    ".#...#..",
    "..#...#.",
    "...#...#",
    "#...#...",
    ".#...#..",
    "..#...#.",
    "...#...#",
  ],
  lightUp: [
    "...#...#",
    "..#...#.",
    ".#...#..",
    "#...#...",
    "...#...#",
    "..#...#.",
    ".#...#..",
    "#...#...",
  ],
};

/** One tile per colour pair; the palette in a workbook is small. */
const patternTiles = new Map<string, CanvasPattern | null>();

export function patternFor(pattern: CellPattern): CanvasPattern | null {
  const key = `${pattern.kind}|${pattern.fg}|${pattern.bg}`;
  const known = patternTiles.get(key);
  if (known !== undefined) return known;
  const rows = PATTERN_TILES[pattern.kind];
  if (!rows) return null;
  const tile = document.createElement("canvas");
  tile.width = 8;
  tile.height = 8;
  const ctx = tile.getContext("2d");
  if (!ctx) return null;
  ctx.fillStyle = pattern.bg;
  ctx.fillRect(0, 0, 8, 8);
  ctx.fillStyle = pattern.fg;
  rows.forEach((row, y) => {
    for (let x = 0; x < row.length; x += 1) {
      if (row[x] === "#") ctx.fillRect(x, y, 1, 1);
    }
  });
  const made = ctx.createPattern(tile, "repeat");
  if (patternTiles.size > 64) patternTiles.clear();
  patternTiles.set(key, made);
  return made;
}

/**
 * A patterned cell's background. The tile is anchored at the sheet's origin, so
 * the hatch continues across cell edges exactly as Excel's does.
 */
export function paintPattern(
  ctx: CanvasRenderingContext2D,
  view: GridView,
  x: number,
  y: number,
  w: number,
  h: number,
  pattern: CellPattern,
): void {
  const tile = patternFor(pattern);
  if (!tile || w <= 0 || h <= 0) return;
  const ox = originX(view);
  const oy = originY(view);
  ctx.save();
  ctx.translate(ox, oy);
  ctx.fillStyle = tile;
  ctx.fillRect(x - ox, y - oy, w, h);
  ctx.restore();
  bumpFillCount();
}
