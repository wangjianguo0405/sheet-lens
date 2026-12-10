/**
 * Where the start page was left: the list it showed (recent or pinned) and the
 * folder picked in its tree. Coming back to the page — most of all from a
 * workbook opened among its files — it opens where the reader left it rather
 * than resetting to the recent list.
 */
const KEY = "sheetlens.welcomeSpot";

export interface WelcomeSpot {
  list: "recent" | "pinned";
  folder: string | null;
}

export function readWelcomeSpot(): WelcomeSpot {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(KEY) ?? "null");
    if (stored !== null && typeof stored === "object" && !Array.isArray(stored)) {
      const value = stored as Record<string, unknown>;
      return {
        list: value.list === "pinned" ? "pinned" : "recent",
        folder: typeof value.folder === "string" && value.folder !== "" ? value.folder : null,
      };
    }
  } catch {
    // A webview that refuses storage simply starts on the recent list.
  }
  return { list: "recent", folder: null };
}

export function storeWelcomeSpot(spot: WelcomeSpot): WelcomeSpot {
  try {
    localStorage.setItem(KEY, JSON.stringify(spot));
  } catch {
    // The page still remembers for this run; it just does not survive.
  }
  return spot;
}
