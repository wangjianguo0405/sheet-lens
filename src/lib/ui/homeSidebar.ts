/**
 * Whether the start page's sidebar is folded away to its icon rail, kept
 * between runs. The rail keeps a column of the same icons — Recent,
 * Favorites, the file tree — and a click on one brings the sidebar back.
 */
const KEY = "sheetlens.homeSidebarCollapsed";

export function readHomeSidebarCollapsed(): boolean {
  try {
    return localStorage.getItem(KEY) === "1";
  } catch {
    return false;
  }
}

export function storeHomeSidebarCollapsed(collapsed: boolean): void {
  try {
    localStorage.setItem(KEY, collapsed ? "1" : "0");
  } catch {
    // The fold still works; the choice just does not survive.
  }
}
