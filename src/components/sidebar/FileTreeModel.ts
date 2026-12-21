import type { DirEntry, FoundFile } from "@/lib/data/fileTree";
import { folderKey } from "@/lib/data/recent";

/** A group's heading, the same type the start page and the sheet list use. */
export const HEAD = "text-[10px] font-medium tracking-wide text-muted-foreground uppercase";

/** The tree's own little buttons, which wait under the pointer like the page's. */
export const ACTION =
  "shrink-0 rounded-sm p-1 text-muted-foreground opacity-0 transition-opacity group-hover:opacity-60 hover:bg-accent hover:text-foreground hover:opacity-100";

/** The header's buttons: in sight without being pointed at. */
export const HEAD_ACTION =
  "shrink-0 rounded-sm p-1 text-muted-foreground transition-colors hover:bg-accent hover:text-foreground";

/** What a workbook's row is coloured — the Excel green the app links in. */
export const LINK = "text-[#107C41]";

/** How many folders a sweep asks the disk for at once. */
export const SWEEP_BATCH = 16;

/** How many rows a sweep opens at once, between paints. */
export const SWEEP_COMMIT = 256;

/** One folder's level: the listing, or the read that failed. */
export type Node =
  | { state: "loading" }
  | { state: "error"; message: string }
  | { state: "ready"; entries: DirEntry[] };

/** What one folder's read answered: its listing, or why it could not be read. */
export type ReadResult = { entries: DirEntry[] } | { error: string };

/** One folder a search passed through, and the workbooks that matched in it. */
export interface SearchNode {
  folders: Map<string, SearchNode>;
  files: FoundFile[];
}

/**
 * Puts the flat results back into the shape they were found in — each root, the
 * folders under it that lead to a match, and the workbooks inside — so the
 * results read as the tree they came from rather than as one long list.
 */
export function pruneToTree(results: FoundFile[]): Map<string, SearchNode> {
  const byRoot = new Map<string, SearchNode>();
  const branch = (): SearchNode => ({ folders: new Map(), files: [] });
  for (const file of results) {
    let node: SearchNode | undefined = byRoot.get(file.root);
    if (!node) {
      node = branch();
      byRoot.set(file.root, node);
    }
    for (const part of file.folder.split(/[\\/]/).filter(Boolean)) {
      let next: SearchNode | undefined = node.folders.get(part);
      if (!next) {
        next = branch();
        node.folders.set(part, next);
      }
      node = next;
    }
    node.files.push(file);
  }
  return byRoot;
}

/**
 * The folders a root has to open before `file`'s row can appear there — the
 * root itself, then each folder down to the one holding the workbook. Empty
 * when the file is not under the root, which is a workbook the tree has
 * nothing to say about.
 *
 * The chain is spelled from `file`, so its rows match the listing they are
 * looked up in.
 */
export function foldersTo(root: string, file: string): string[] {
  const sep = file.includes("\\") ? "\\" : "/";
  const rootKey = folderKey(root);
  if (!folderKey(file).startsWith(rootKey + sep)) return [];
  const parts = file.slice(rootKey.length + sep.length).split(/[\\/]/);
  parts.pop(); // the workbook itself
  const folders = [root];
  let at = root;
  for (const part of parts) {
    at = childKey(at, part);
    folders.push(at);
  }
  return folders;
}

/** A folder's full path, spelled with the separator `base` already uses. */
export function childKey(base: string, name: string): string {
  if (base.endsWith("\\") || base.endsWith("/")) return base + name;
  return base + (base.includes("\\") ? "\\" : "/") + name;
}

/** Whether folder key `other` sits inside `key` — the separator matters, so `work\ab` is not under `work\a`. */
export function underFolder(key: string, other: string): boolean {
  if (!other.startsWith(key)) return false;
  const rest = other.slice(key.length);
  return rest.startsWith("\\") || rest.startsWith("/");
}

/** The folder a workbook sits in: the path with its own name taken off. */
export function parentOf(path: string): string {
  const cut = path.replace(/[\\/]+$/, "");
  const at = Math.max(cut.lastIndexOf("\\"), cut.lastIndexOf("/"));
  return at > 0 ? cut.slice(0, at) : cut;
}

/** Every key in a search branch, the branch's own included. */
export function searchKeys(key: string, node: SearchNode): string[] {
  const keys = [key];
  for (const [name, child] of node.folders) {
    keys.push(...searchKeys(childKey(key, name), child));
  }
  return keys;
}

/** What a folder's menu offers for opening and folding the rows below it. */
export interface FoldActions {
  expanded: boolean;
  toggle: () => void;
  expand: () => void;
  collapse: () => void;
}
