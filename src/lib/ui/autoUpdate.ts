/**
 * Whether the app asks the update channel by itself: at startup and every few
 * hours after that. Off, the check only happens when asked for from the
 * settings page — a copy kept for reading need not talk to the network at all.
 */
const KEY = "sheetlens.autoUpdateCheck";

export function readAutoUpdate(): boolean {
  try {
    return localStorage.getItem(KEY) !== "0";
  } catch {
    // A webview that refuses storage keeps the default.
    return true;
  }
}

export function storeAutoUpdate(on: boolean): boolean {
  try {
    localStorage.setItem(KEY, on ? "1" : "0");
  } catch {
    // The switch still moves; the choice just does not survive.
  }
  return on;
}
