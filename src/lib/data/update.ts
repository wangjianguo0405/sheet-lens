import { invoke } from "@tauri-apps/api/core";
import { listen, type UnlistenFn } from "@tauri-apps/api/event";

export interface UpdateStatus {
  /** The version this build reports. */
  version: string;
  /**
   * How this copy replaces itself: a portable copy swaps its executable in
   * place, an installed one hands the update to the package. Null when it
   * cannot update itself at all.
   */
  channel: "portable" | "installed" | null;
}

export interface Release {
  version: string;
  notes: string | null;
}

/** A verified download waiting in the cache for the reader to install it. */
export interface DownloadedUpdate {
  cache_id: string;
  version: string;
  portable: boolean;
  release_notes: string | null;
  downloaded_at: number;
}

export type UpdateDownloadState =
  | { state: "idle" }
  | {
      state: "downloading";
      attempt_id: string;
      version: string;
      progress: UpdateProgress | null;
    }
  | { state: "ready"; update: DownloadedUpdate };

export interface UpdateProgress {
  downloaded: number;
  total: number;
  attempt_id: string;
  version: string;
}

export function updateStatus(): Promise<UpdateStatus> {
  return invoke<UpdateStatus>("update_status");
}

/** One published release, as the changelog lists it. */
export interface ReleaseNote {
  /** The tag without its leading v. */
  version: string;
  /** ISO date the release was published, or null when GitHub did not say. */
  published: string | null;
  /** The release body, which is that version's section of the changelog. */
  notes: string | null;
}

/**
 * Every published release, newest first — the changelog the settings page
 * lists. Read from GitHub's public API, which needs no token for a public
 * repository; one page of fifteen covers the project's history, and opening
 * the page costs one request against a limit of sixty an hour.
 */
export async function listReleases(): Promise<ReleaseNote[]> {
  const response = await fetch(
    "https://api.github.com/repos/wangjianguo0405/sheet-lens/releases?per_page=15",
    { headers: { Accept: "application/vnd.github+json" } },
  );
  if (!response.ok) throw new Error(`GitHub answered ${response.status}`);
  const rows = (await response.json()) as {
    tag_name: string;
    published_at: string | null;
    body: string | null;
    prerelease: boolean;
    draft: boolean;
  }[];
  return rows
    .filter((row) => !row.prerelease && !row.draft)
    .map((row) => ({
      version: row.tag_name.replace(/^v/, ""),
      published: row.published_at,
      notes: row.body,
    }));
}

/** Whether `a` is a newer dotted version than `b`. */
export function isNewerVersion(a: string, b: string): boolean {
  const left = a.split(".").map((part) => Number(part) || 0);
  const right = b.split(".").map((part) => Number(part) || 0);
  for (let index = 0; index < Math.max(left.length, right.length); index += 1) {
    const difference = (left[index] ?? 0) - (right[index] ?? 0);
    if (difference !== 0) return difference > 0;
  }
  return false;
}

/**
 * Returns the newer release, or null when this build is already the latest.
 *
 * `locale` picks which of the release's translated notes to read; the manifest
 * also carries English, which is what comes back for anything else.
 */
export function checkForUpdate(locale: string): Promise<Release | null> {
  return invoke<Release | null>("update_check", { locale });
}

/** Downloads and verifies `version` into the cache without installing it. */
export function downloadUpdate(version: string, attemptId: string): Promise<DownloadedUpdate> {
  return invoke<DownloadedUpdate>("update_download", { version, attemptId });
}

/** The state of the process-wide download, shared across windows. */
export function getUpdateDownloadState(): Promise<UpdateDownloadState> {
  return invoke<UpdateDownloadState>("update_download_state");
}

/** Restores a verified download left in the cache by an earlier run. */
export function getDownloadedUpdate(): Promise<DownloadedUpdate | null> {
  return invoke<DownloadedUpdate | null>("update_downloaded");
}

/** Throws away a cached download that is no longer wanted. */
export function discardDownloadedUpdate(cacheId: string): Promise<void> {
  return invoke<void>("update_discard", { cacheId });
}

/**
 * Installs the downloaded update from the cache. The portable channel stages
 * the swap and waits for `restartToApply`; the installed channel starts the
 * installer and exits this process.
 */
export function installUpdate(): Promise<void> {
  return invoke<void>("update_install");
}

/** Exits, so the staged executable can replace this one and start in its place. */
export function restartToApply(): Promise<void> {
  return invoke<void>("update_restart");
}

/** Stops the download started under `attemptId`. */
export function cancelUpdate(attemptId: string): Promise<void> {
  return invoke<void>("update_cancel", { attemptId });
}

/**
 * Download progress during `downloadUpdate`. Sent only when the server
 * announced a length, so a listener may legitimately hear nothing at all — read
 * a missing event as "unknown", never as "stalled".
 */
export function onUpdateProgress(handler: (progress: UpdateProgress) => void): Promise<UnlistenFn> {
  return listen<UpdateProgress>("update-progress", (event) => handler(event.payload));
}
