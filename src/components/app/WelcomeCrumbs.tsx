import { ArrowLeft, ArrowRight, ArrowUp, ChevronRight } from "lucide-react";
import { Fragment } from "react";
import { useTranslation } from "react-i18next";

import { parentOf } from "@/components/sidebar/FileTreeModel";
import { Hint } from "@/components/shared/Hint";
import { Button } from "@/components/ui/button";
import { readTreeRoots, relativeUnderRoots } from "@/lib/data/fileTree";
import { fileName, folderKey } from "@/lib/data/recent";
import { cn } from "@/lib/ui/utils";

/** The folders the page has shown, and where in that run it stands. */
export interface Trail {
  paths: string[];
  at: number;
}

/**
 * The folder being browsed as crumbs from the tree root it sits under, plus
 * the parent an Up button would step to. A folder outside every root has a
 * single crumb and nowhere to go up — the tree it came from no longer
 * contains it.
 */
function browsingOf(folder: string) {
  const root = readTreeRoots().find((one) => relativeUnderRoots([one], folder) !== null);
  if (!root) {
    return { crumbs: [{ path: folder, name: fileName(folder) }], up: null };
  }
  const sep = folder.includes("\\") ? "\\" : "/";
  // At the root itself, `relativeUnderRoots` answers with the root's own
  // name rather than nothing, which would make a second crumb of it.
  const atRoot = folderKey(folder) === folderKey(root);
  const relative = atRoot ? "" : (relativeUnderRoots([root], folder) ?? "");
  const crumbs = [{ path: root, name: fileName(root) }];
  let at = root;
  for (const part of relative.split(/[\\/]/).filter(Boolean)) {
    at = `${at.replace(/[\\/]+$/, "")}${sep}${part}`;
    crumbs.push({ path: at, name: part });
  }
  const parent = parentOf(folder);
  const up = !atRoot && relativeUnderRoots([root], parent) !== null ? parent : null;
  return { crumbs, up };
}

/** The back, forward and up buttons with the crumb path, as a file manager's. */
export function WelcomeCrumbs({
  folder,
  trail,
  onStep,
  onSelect,
}: {
  folder: string;
  trail: Trail;
  /** Steps back (`-1`) or forward (`1`) through the folders this page showed. */
  onStep: (delta: number) => void;
  onSelect: (path: string) => void;
}) {
  const { t } = useTranslation();
  const browsing = browsingOf(folder);

  return (
    <div className="mt-2 flex min-w-0 items-center gap-0.5 text-xs text-muted-foreground">
      <Hint label={t("welcome.back")}>
        <Button
          size="sm"
          variant="ghost"
          className="h-6 w-6 shrink-0 p-0"
          aria-label={t("welcome.back")}
          disabled={trail.at <= 0}
          onClick={() => onStep(-1)}
        >
          <ArrowLeft className="size-3.5" />
        </Button>
      </Hint>
      <Hint label={t("welcome.forward")}>
        <Button
          size="sm"
          variant="ghost"
          className="h-6 w-6 shrink-0 p-0"
          aria-label={t("welcome.forward")}
          disabled={trail.at >= trail.paths.length - 1}
          onClick={() => onStep(1)}
        >
          <ArrowRight className="size-3.5" />
        </Button>
      </Hint>
      <Hint label={t("welcome.up")}>
        <Button
          size="sm"
          variant="ghost"
          className="h-6 w-6 shrink-0 p-0"
          aria-label={t("welcome.up")}
          disabled={browsing.up === null}
          onClick={() => {
            if (browsing.up) onSelect(browsing.up);
          }}
        >
          <ArrowUp className="size-3.5" />
        </Button>
      </Hint>
      <div className="flex min-w-0 items-center gap-0.5 overflow-hidden">
        {browsing.crumbs.map((crumb, index) => (
          <Fragment key={crumb.path}>
            {index > 0 && <ChevronRight className="size-3 shrink-0 opacity-50" />}
            <button
              type="button"
              onClick={() => onSelect(crumb.path)}
              className={cn(
                "min-w-0 truncate rounded-sm px-1 py-0.5 hover:bg-accent/60 hover:text-foreground",
                index === browsing.crumbs.length - 1 && "shrink-0 font-medium text-foreground",
              )}
            >
              {crumb.name}
            </button>
          </Fragment>
        ))}
      </div>
    </div>
  );
}
