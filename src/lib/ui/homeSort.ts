/**
 * The order the start page's table keeps, kept between runs. It starts on the
 * name, A to Z, the way Explorer's own table does, so the Name head carries
 * its arrow from the first frame. Folders stay above the workbooks whichever
 * column is chosen.
 */
import type { HomeColumns } from "@/lib/ui/homeColumns";

const KEY = "sheetlens.homeSort";

export type HomeSortKey = keyof HomeColumns;

export interface HomeSort {
  key: HomeSortKey;
  /** Descending — Z to A, newest first, largest first. */
  desc: boolean;
}

const KEYS: readonly HomeSortKey[] = ["name", "location", "modified", "size"];

const DEFAULT: HomeSort = { key: "name", desc: false };

export function readHomeSort(): HomeSort {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(KEY) ?? "null");
    if (stored !== null && typeof stored === "object" && !Array.isArray(stored)) {
      const value = stored as Record<string, unknown>;
      if (typeof value.key === "string" && (KEYS as readonly string[]).includes(value.key)) {
        return { key: value.key as HomeSortKey, desc: value.desc === true };
      }
    }
  } catch {
    // A webview that refuses storage starts in the default order.
  }
  return { ...DEFAULT };
}

export function storeHomeSort(sort: HomeSort): void {
  try {
    localStorage.setItem(KEY, JSON.stringify(sort));
  } catch {
    // The order still changes; the choice just does not survive.
  }
}

/** A clicked head: the sorted one turns its arrow round, a new one starts ascending. */
export function nextHomeSort(current: HomeSort, key: HomeSortKey): HomeSort {
  return current.key === key ? { key, desc: !current.desc } : { key, desc: false };
}
