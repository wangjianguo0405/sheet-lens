/**
 * Which of the start page's own panels are shown. Its sidebar tree has a flag
 * of its own — the workbook's is `treeShown` — so hiding it on the start page
 * does not take the tree away beside a workbook.
 */
const KEY = "sheetlens.welcomeColumns";

export interface WelcomeColumns {
  tree: boolean;
}

export function readWelcomeColumns(): WelcomeColumns {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(KEY) ?? "null");
    if (stored !== null && typeof stored === "object" && !Array.isArray(stored)) {
      const value = stored as Record<string, unknown>;
      return { tree: value.tree !== false };
    }
  } catch {
    // A webview that refuses storage simply shows the tree.
  }
  return { tree: true };
}

export function storeWelcomeColumns(columns: WelcomeColumns): WelcomeColumns {
  try {
    localStorage.setItem(KEY, JSON.stringify(columns));
  } catch {
    // The columns still change; the choice just does not survive.
  }
  return columns;
}
