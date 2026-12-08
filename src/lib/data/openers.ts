import { invoke } from "@tauri-apps/api/core";

/** A program that can open a workbook, as this machine registered it. */
export interface Opener {
  name: string;
  exe: string;
}

/**
 * The programs already looked up, by file extension. The machine's own list
 * does not change while the app is up, and a context menu asks every time it
 * opens — the answer is worth keeping between them.
 */
const openers = new Map<string, Opener[]>();

/** The extension a path ends with, as a ProgID extension is spelled. */
function extensionOf(path: string): string {
  const dot = path.lastIndexOf(".");
  const slash = Math.max(path.lastIndexOf("\\"), path.lastIndexOf("/"));
  return dot > slash ? path.slice(dot).toLowerCase() : "";
}

/**
 * The programs this machine offers for a workbook, by name and executable.
 * A machine with none, or no desktop behind the call at all, simply has an
 * empty list — the default app is always there.
 */
export async function listOpeners(path: string): Promise<Opener[]> {
  const extension = extensionOf(path);
  if (!extension) return [];
  const known = openers.get(extension);
  if (known) return known;
  try {
    const found = await invoke<Opener[]>("list_openers", { path });
    openers.set(extension, found);
    return found;
  } catch {
    return [];
  }
}

/** Opens a workbook with one of the programs `listOpeners` named. */
export function openWith(path: string, exe: string): Promise<void> {
  return invoke<void>("open_with", { path, exe });
}
