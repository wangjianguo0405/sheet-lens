/**
 * The widths of the start page's four columns, in pixels, kept between runs.
 *
 * They are dragged at the header the way a file manager's columns are, and a
 * width that is out of range in storage is pulled back rather than trusted —
 * a bad number in local storage should not leave a column unusable.
 */
const KEY = "sheetlens.homeColumns";

export interface HomeColumns {
  name: number;
  location: number;
  modified: number;
  size: number;
}

export const HOME_COLUMN_MIN: HomeColumns = {
  name: 140,
  location: 100,
  modified: 90,
  size: 60,
};

export const HOME_COLUMN_MAX = 800;

const DEFAULT: HomeColumns = {
  name: 340,
  location: 280,
  modified: 130,
  size: 90,
};

function clamp(value: number, fallback: number, min: number): number {
  if (!Number.isFinite(value)) return fallback;
  return Math.min(HOME_COLUMN_MAX, Math.max(min, Math.round(value)));
}

export function readHomeColumns(): HomeColumns {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(KEY) ?? "null");
    if (stored !== null && typeof stored === "object" && !Array.isArray(stored)) {
      const value = stored as Record<string, unknown>;
      return {
        name: clamp(value.name as number, DEFAULT.name, HOME_COLUMN_MIN.name),
        location: clamp(value.location as number, DEFAULT.location, HOME_COLUMN_MIN.location),
        modified: clamp(value.modified as number, DEFAULT.modified, HOME_COLUMN_MIN.modified),
        size: clamp(value.size as number, DEFAULT.size, HOME_COLUMN_MIN.size),
      };
    }
  } catch {
    // A webview that refuses storage simply starts from the defaults.
  }
  return { ...DEFAULT };
}

export function storeHomeColumns(columns: HomeColumns): void {
  try {
    localStorage.setItem(KEY, JSON.stringify(columns));
  } catch {
    // The widths still change; the choice just does not survive.
  }
}
