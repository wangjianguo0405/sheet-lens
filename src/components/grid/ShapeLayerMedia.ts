import { useEffect, useState } from "react";

import { readMedia } from "@/lib/data/excel";

/** The media types a browser can draw. WMF and EMF, which older documents use
 * for clip art, cannot be shown and are left out rather than shown broken. */
const MIME: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  svg: "image/svg+xml",
  webp: "image/webp",
  tif: "image/tiff",
  tiff: "image/tiff",
};

/** Images already read, keyed by workbook, read and part, so a sheet switch
 * does not ask for them again — and so a file read again does not answer with
 * the pictures it had the first time. */
const mediaCache = new Map<string, string>();

const mediaKey = (path: string, revision: number, part: string) => `${path}#${revision}#${part}`;

export function mimeOf(part: string): string | null {
  const extension = part.split(".").pop()?.toLowerCase() ?? "";
  return MIME[extension] ?? null;
}

/** Reads every image a sheet's shapes refer to, once each, in one call. */
export function useMedia(path: string, parts: string[], revision: number): Map<string, string> {
  const [, bump] = useState(0);

  // A workbook read again is another workbook wearing the same path: the parts
  // it names are the same parts (`xl/media/image3.png`), and they now hold
  // something else. Everything cached for the previous read goes, and nothing
  // will ask for it again.
  useEffect(() => {
    const mine = `${path}#${revision}#`;
    for (const key of [...mediaCache.keys()]) {
      if (key.startsWith(`${path}#`) && !key.startsWith(mine)) mediaCache.delete(key);
    }
  }, [path, revision]);

  useEffect(() => {
    let alive = true;
    const missing = parts.filter((part) => !mediaCache.has(mediaKey(path, revision, part)));
    if (missing.length > 0) {
      readMedia(path, missing)
        .then((found) => {
          for (const [part, data] of Object.entries(found)) {
            mediaCache.set(mediaKey(path, revision, part), data);
          }
          if (alive) bump((tick) => tick + 1);
        })
        .catch(() => {
          // A picture we cannot read is simply not drawn; the cells still are.
        });
    }
    return () => {
      alive = false;
    };
  }, [path, revision, parts]);

  const ready = new Map<string, string>();
  for (const part of parts) {
    const data = mediaCache.get(mediaKey(path, revision, part));
    if (data) ready.set(part, data);
  }
  return ready;
}
