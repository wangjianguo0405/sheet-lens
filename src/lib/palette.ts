/**
 * The colours every colour menu offers, and the ones the reader has just used.
 *
 * One set for the whole app rather than one per menu: a cell's fill, a review
 * mark and a sheet tab's colour are all chosen from the same palette in Excel,
 * and the colours a reader reaches for are the same colours wherever they are
 * pointing. Only the colours they are *pointing at* differ, and that is the
 * state each menu keeps for itself.
 */

/**
 * Excel's own Standard Colours row, so the palette is the one a reader already
 * knows rather than a set invented here.
 */
export const STANDARD_COLORS = [
  "#C00000",
  "#FF0000",
  "#FFC000",
  "#FFFF00",
  "#92D050",
  "#00B050",
  "#00B0F0",
  "#0070C0",
  "#002060",
  "#7030A0",
];

/**
 * The classic Office theme Excel 2007-2010 ships, in the order the palette grid
 * shows it: the two backgrounds and two texts, then the six accents. A file
 * with no theme of its own — an older format, or an `.ods` — is shown this one,
 * which is the theme most of the corpus carries.
 */
const CLASSIC_THEME = [
  "#FFFFFF",
  "#000000",
  "#EEECE1",
  "#1F497D",
  "#4F81BD",
  "#C0504D",
  "#9BBB59",
  "#8064A2",
  "#4BACC6",
  "#F79646",
];

/**
 * The classic theme's five variant rows, exactly as Excel draws them under the
 * base row. Read from Excel itself (`Interior.ThemeColor` + `TintAndShade` at
 * the ladder percentages, then `Interior.Color`), not computed: Excel's own
 * transform lands a point off a plain HSL tint in places, and the swatch must
 * match what clicking it applies.
 */
const CLASSIC_TINTS = [
  [
    "#F2F2F2",
    "#808080",
    "#DDD9C4",
    "#C5D9F1",
    "#DCE6F1",
    "#F2DCDB",
    "#EBF1DE",
    "#E4DFEC",
    "#DAEEF3",
    "#FDE9D9",
  ],
  [
    "#D9D9D9",
    "#595959",
    "#C4BD97",
    "#8DB4E2",
    "#B8CCE4",
    "#E6B8B7",
    "#D8E4BC",
    "#CCC0DA",
    "#B7DEE8",
    "#FCD5B4",
  ],
  [
    "#BFBFBF",
    "#404040",
    "#948A54",
    "#538DD5",
    "#95B3D7",
    "#DA9694",
    "#C4D79B",
    "#B1A0C7",
    "#92CDDC",
    "#FABF8F",
  ],
  [
    "#A6A6A6",
    "#262626",
    "#494529",
    "#16365C",
    "#366092",
    "#963634",
    "#76933C",
    "#60497A",
    "#31869B",
    "#E26B0A",
  ],
  [
    "#808080",
    "#0D0D0D",
    "#1D1B10",
    "#0F243E",
    "#244062",
    "#632523",
    "#4F6228",
    "#403151",
    "#215967",
    "#974706",
  ],
];

/**
 * The Office 2013+ theme Excel 16 opens a new workbook with — the other stock
 * theme in the corpus. Its grid was read from Excel the same way.
 */
const MODERN_THEME = [
  "#FFFFFF",
  "#000000",
  "#E7E6E6",
  "#44546A",
  "#4472C4",
  "#ED7D31",
  "#A5A5A5",
  "#FFC000",
  "#5B9BD5",
  "#70AD47",
];

const MODERN_TINTS = [
  [
    "#F2F2F2",
    "#808080",
    "#D0CECE",
    "#D6DCE4",
    "#D9E1F2",
    "#FCE4D6",
    "#EDEDED",
    "#FFF2CC",
    "#DDEBF7",
    "#E2EFDA",
  ],
  [
    "#D9D9D9",
    "#595959",
    "#AEAAAA",
    "#ACB9CA",
    "#B4C6E7",
    "#F8CBAD",
    "#DBDBDB",
    "#FFE699",
    "#BDD7EE",
    "#C6E0B4",
  ],
  [
    "#BFBFBF",
    "#404040",
    "#757171",
    "#8497B0",
    "#8EA9DB",
    "#F4B084",
    "#C9C9C9",
    "#FFD966",
    "#9BC2E6",
    "#A9D08E",
  ],
  [
    "#A6A6A6",
    "#262626",
    "#3A3838",
    "#333F4F",
    "#305496",
    "#C65911",
    "#7B7B7B",
    "#BF8F00",
    "#2F75B5",
    "#548235",
  ],
  [
    "#808080",
    "#0D0D0D",
    "#161616",
    "#222B35",
    "#203764",
    "#833C0C",
    "#525252",
    "#806000",
    "#1F4E78",
    "#375623",
  ],
];

/** The two stock themes, recognised by their base colours. */
const STOCK: { base: string[]; tints: string[][] }[] = [
  { base: CLASSIC_THEME, tints: CLASSIC_TINTS },
  { base: MODERN_THEME, tints: MODERN_TINTS },
];

/** One variant of a theme colour: mixed that far toward white, or toward black. */
type Step = { light: number } | { dark: number };

/**
 * The five variants Excel draws under each theme colour, as the steps that make
 * them. Both ends of the grid take their own ladder: a lighter white would
 * still be white, so Background 1 only darkens, Text 1 only lightens, and
 * Background 2 — a pale colour of its own — has a darker ladder of its own.
 * Text 2 and the six accents are lighter 80/60/40, then darker 25/50.
 */
const STEPS: Step[][] = [
  [{ dark: 0.05 }, { dark: 0.15 }, { dark: 0.25 }, { dark: 0.35 }, { dark: 0.5 }],
  [{ light: 0.5 }, { light: 0.35 }, { light: 0.25 }, { light: 0.15 }, { light: 0.05 }],
  [{ dark: 0.1 }, { dark: 0.25 }, { dark: 0.5 }, { dark: 0.75 }, { dark: 0.9 }],
  [{ light: 0.8 }, { light: 0.6 }, { light: 0.4 }, { dark: 0.25 }, { dark: 0.5 }],
  [{ light: 0.8 }, { light: 0.6 }, { light: 0.4 }, { dark: 0.25 }, { dark: 0.5 }],
  [{ light: 0.8 }, { light: 0.6 }, { light: 0.4 }, { dark: 0.25 }, { dark: 0.5 }],
  [{ light: 0.8 }, { light: 0.6 }, { light: 0.4 }, { dark: 0.25 }, { dark: 0.5 }],
  [{ light: 0.8 }, { light: 0.6 }, { light: 0.4 }, { dark: 0.25 }, { dark: 0.5 }],
  [{ light: 0.8 }, { light: 0.6 }, { light: 0.4 }, { dark: 0.25 }, { dark: 0.5 }],
  [{ light: 0.8 }, { light: 0.6 }, { light: 0.4 }, { dark: 0.25 }, { dark: 0.5 }],
];

const HEX = /^#[0-9a-f]{6}$/i;

/** A colour as hue (degrees), saturation and lightness, each in 0–1 but hue. */
function hslOf(hex: string): [number, number, number] {
  const r = parseInt(hex.slice(1, 3), 16) / 255;
  const g = parseInt(hex.slice(3, 5), 16) / 255;
  const b = parseInt(hex.slice(5, 7), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  const d = max - min;
  let h = 0;
  let s = 0;
  if (d !== 0) {
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h *= 60;
  }
  return [h, s, l];
}

function hexOf(h: number, s: number, l: number): string {
  h = ((h % 360) + 360) % 360;
  const c = (1 - Math.abs(2 * l - 1)) * s;
  const x = c * (1 - Math.abs(((h / 60) % 2) - 1));
  const m = l - c / 2;
  const rgb: [number, number, number] =
    h < 60
      ? [c, x, 0]
      : h < 120
        ? [x, c, 0]
        : h < 180
          ? [0, c, x]
          : h < 240
            ? [0, x, c]
            : h < 300
              ? [x, 0, c]
              : [c, 0, x];
  return (
    "#" +
    rgb
      .map((v) =>
        Math.floor(Math.max(0, Math.min(1, v + m)) * 255)
          .toString(16)
          .padStart(2, "0"),
      )
      .join("")
      .toUpperCase()
  );
}

/** One theme colour with one step applied, the way a DrawingML tint/shade does. */
function shade(hex: string, step: Step): string {
  const [h, s, l] = hslOf(hex);
  const next = "light" in step ? l + (1 - l) * step.light : l * (1 - step.dark);
  return hexOf(h, s, next);
}

let workbookTheme: string[] | null = null;

/**
 * The theme of the workbook on screen, as its ten base colours. The palette
 * belongs to the workbook rather than the app: Excel offers the colours the
 * open file carries, and a document made with the Office 2007 theme offers a
 * different grid from one made with the 2013 theme.
 */
export function setWorkbookTheme(colors: string[] | null): void {
  workbookTheme =
    colors !== null && colors.length === 10 && colors.every((color) => HEX.test(color))
      ? colors
      : null;
}

/**
 * The palette's theme block the way Excel lays it out: the ten base colours
 * across, and the five variants under each, lighter tints first and the
 * darkest at the foot.
 */
export function themeColors(): string[][] {
  const base = workbookTheme ?? CLASSIC_THEME;
  for (const stock of STOCK) {
    if (base.every((color, at) => color.toUpperCase() === stock.base[at])) {
      return [stock.base, ...stock.tints];
    }
  }
  return [
    base,
    ...STEPS[0].map((_, row) => base.map((color, col) => shade(color, STEPS[col][row]))),
  ];
}

/**
 * What the paint bucket starts out holding, and fills with on its own: the
 * theme's light gold, which is a shade a cell's text still reads through.
 */
export const DEFAULT_COLOR = "#FFE699";

/**
 * Whether a stored value is a colour some palette could have put there. The
 * palettes follow the open workbook's theme, so there is no fixed set to check
 * against — a colour picked from one workbook's grid is a real one when the
 * next workbook's menu shows the row of colours just used.
 */
export function isPaletteColor(value: unknown): value is string {
  return typeof value === "string" && HEX.test(value);
}

/** How many of them a palette shows, which is one row of them. */
export const RECENT_SHOWN = 10;

const RECENT_KEY = "sheetlens.recentColors";

/**
 * The colours last picked anywhere, most recent first.
 *
 * Kept apart from the menus that show them, because the row is the same row in
 * all of them: a colour used to mark a cell is one the reader may well reach for
 * again on a sheet tab.
 */
export function readRecentColors(): string[] {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(RECENT_KEY) ?? "[]");
    if (!Array.isArray(stored)) return [];
    return stored.filter(isPaletteColor).slice(0, RECENT_SHOWN);
  } catch {
    // A webview that refuses storage, or a value it wrote badly, has no list.
    return [];
  }
}

/** Puts `fill` at the head of that list, where a palette will show it. */
export function rememberColor(fill: string): void {
  try {
    const next = [fill, ...readRecentColors().filter((other) => other !== fill)];
    localStorage.setItem(RECENT_KEY, JSON.stringify(next.slice(0, RECENT_SHOWN)));
  } catch {
    // As above: the colour is still used, it just does not survive the window.
  }
}
