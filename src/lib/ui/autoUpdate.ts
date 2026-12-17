/**
 * Whether the app checks for updates by itself and downloads a newer release
 * into its cache: at startup and every few hours after that. Off, checks only
 * happen from Update management. Installing still always asks first.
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
