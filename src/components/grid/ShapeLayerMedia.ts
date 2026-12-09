import { useEffect, useState } from "react";

import { readMedia, type MediaImage } from "@/lib/data/excel";

/** Images already read, keyed by workbook, read and part, so a sheet switch
 * does not ask for them again — and so a file read again does not answer with
 * the pictures it had the first time. */
const mediaCache = new Map<string, MediaImage>();

const mediaKey = (path: string, revision: number, part: string) => `${path}#${revision}#${part}`;

/** Reads every image a sheet's shapes refer to, once each, in one call. */
export function useMedia(path: string, parts: string[], revision: number): Map<string, MediaImage> {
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
          for (const [part, image] of Object.entries(found)) {
            mediaCache.set(mediaKey(path, revision, part), image);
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

  const ready = new Map<string, MediaImage>();
  for (const part of parts) {
    const image = mediaCache.get(mediaKey(path, revision, part));
    if (image) ready.set(part, image);
  }
  return ready;
}
