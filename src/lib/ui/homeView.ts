/**
 * How the start page's file list is drawn, kept between runs: the details
 * table at one of three sizes, a compact list, or icons at one of three sizes.
 * Ctrl+wheel over the list steps through them the way Explorer's does — the
 * details table grows through its sizes first — and the button beside the
 * count picks one outright.
 */
export const HOME_VIEWS = [
  "details",
  "detailsMedium",
  "detailsLarge",
  "list",
  "listMedium",
  "listLarge",
  "small",
  "medium",
  "large",
] as const;

export type HomeView = (typeof HOME_VIEWS)[number];

/** The five entries the view menu offers; each table has three sizes of its own. */
export const HOME_VIEW_MENU = ["details", "list", "small", "medium", "large"] as const;

export type HomeViewMenu = (typeof HOME_VIEW_MENU)[number];

/** Which menu entry a view belongs to — a table's three sizes share one. */
export function viewMenuOf(view: HomeView): HomeViewMenu {
  if (view === "detailsMedium" || view === "detailsLarge") return "details";
  if (view === "listMedium" || view === "listLarge") return "list";
  return view;
}

const KEY = "sheetlens.homeView";

export function readHomeView(): HomeView {
  try {
    const stored = localStorage.getItem(KEY);
    if (stored !== null && (HOME_VIEWS as readonly string[]).includes(stored)) {
      return stored as HomeView;
    }
  } catch {
    // A webview that refuses storage simply starts on the details table.
  }
  return "details";
}

export function storeHomeView(view: HomeView): void {
  try {
    localStorage.setItem(KEY, view);
  } catch {
    // The view still changes; the choice just does not survive.
  }
}
