import { useEffect, useState } from "react";

import { listOpeners, type Opener } from "@/lib/data/openers";

/**
 * The programs this machine can open `path` with. The answer arrives after
 * the menu is already up; until it does — and on a machine that has nothing
 * registered — the default app is the whole submenu.
 */
export function useOpeners(path: string): Opener[] {
  const [found, setFound] = useState<Opener[]>([]);
  useEffect(() => {
    let alive = true;
    void listOpeners(path).then((openers) => {
      if (alive) setFound(openers);
    });
    return () => {
      alive = false;
    };
  }, [path]);
  return found;
}
