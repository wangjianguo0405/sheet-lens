import { invoke } from "@tauri-apps/api/core";

export interface FileInfo {
  path: string;
  /** Bytes, or null when the file has moved or cannot be read. */
  size: number | null;
  /** Milliseconds since the Unix epoch, or null for the same reason. */
  modified: number | null;
}

/** Size and modification time for the start page's table, in one round trip. */
export function fileInfo(paths: string[]): Promise<FileInfo[]> {
  return invoke<FileInfo[]>("file_info", { paths });
}
