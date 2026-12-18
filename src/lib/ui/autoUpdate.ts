/**
 * How the app keeps itself current, kept between runs: whether it checks for
 * updates by itself and how often, and whether a newer release is downloaded
 * into the cache without asking. Installing still always waits for the reader.
 */
const CHECK_KEY = "sheetlens.autoUpdateCheck";
const INTERVAL_KEY = "sheetlens.updateIntervalHours";
const DOWNLOAD_KEY = "sheetlens.autoDownloadUpdate";

/** The intervals the settings page offers, in hours. */
export const UPDATE_INTERVAL_HOURS = [1, 4, 12, 24] as const;

export const DEFAULT_UPDATE_INTERVAL_HOURS = 4;

export interface UpdatePreferences {
  /** Whether the app checks for updates by itself: at startup and on the interval. */
  check: boolean;
  /** How often the background check runs, in hours; one of UPDATE_INTERVAL_HOURS. */
  intervalHours: number;
  /** Whether a newer release found by a check is downloaded automatically. */
  download: boolean;
}

export function readUpdatePreferences(): UpdatePreferences {
  try {
    const check = localStorage.getItem(CHECK_KEY) !== "0";
    const storedInterval = Number(localStorage.getItem(INTERVAL_KEY));
    const intervalHours = (UPDATE_INTERVAL_HOURS as readonly number[]).includes(storedInterval)
      ? storedInterval
      : DEFAULT_UPDATE_INTERVAL_HOURS;
    // Before the switches were split, the one old switch meant both checking
    // and downloading, so a copy that turned it off keeps both off.
    const storedDownload = localStorage.getItem(DOWNLOAD_KEY);
    const download = storedDownload !== null ? storedDownload === "1" : check;
    return { check, intervalHours, download };
  } catch {
    // A webview that refuses storage keeps the defaults.
    return { check: true, intervalHours: DEFAULT_UPDATE_INTERVAL_HOURS, download: true };
  }
}

export function storeUpdatePreferences(preferences: UpdatePreferences): UpdatePreferences {
  try {
    localStorage.setItem(CHECK_KEY, preferences.check ? "1" : "0");
    localStorage.setItem(INTERVAL_KEY, String(preferences.intervalHours));
    localStorage.setItem(DOWNLOAD_KEY, preferences.download ? "1" : "0");
  } catch {
    // The switches still move; the choices just do not survive.
  }
  return preferences;
}
