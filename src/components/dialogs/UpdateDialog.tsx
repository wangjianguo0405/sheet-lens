import { useCallback, useEffect, useRef, useState } from "react";
import { Download } from "lucide-react";
import { Trans, useTranslation } from "react-i18next";

import { Button } from "@/components/ui/button";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import {
  cancelUpdate,
  checkForUpdate,
  installUpdate,
  onUpdateProgress,
  restartToApply,
  type Release,
  type UpdateProgress,
  type UpdateStatus,
} from "@/lib/data/update";

interface UpdateDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  status: UpdateStatus | null;
  /** Lets the toolbar mark its button when a release is waiting. */
  onAvailableChange: (available: boolean) => void;
}

/**
 * `installing` covers the download and the checks, which the window cannot
 * report progress for; `restarting` is the point of no return, since the app
 * exits and the staged build takes over.
 */
type Phase = "checking" | "ready" | "installing" | "restarting";

/**
 * A release's notes, which are that version's section of the changelog.
 *
 * They arrive grouped under `### Added`, `### Improved` and `### Fixed`, and
 * those markers are not something to put in front of anyone as punctuation: a
 * group name gets a line of its own and the rest is shown as it was written.
 * Nothing else is markup — the notes are prose and bullets. When several
 * releases are being skipped, each section is introduced by `## <version>`.
 */
function Notes({ text }: { text: string }) {
  return (
    <div className="max-h-40 space-y-0.5 overflow-auto rounded border border-border bg-muted/40 p-2 text-[11px] text-muted-foreground">
      {text.split("\n").map((line, index) => {
        const version = /^##\s+(.+)$/.exec(line);
        if (version) {
          return (
            <p key={index} className="pt-2 text-xs font-semibold text-foreground first:pt-0">
              {version[1]}
            </p>
          );
        }
        const group = /^###\s+(.+)$/.exec(line);
        if (group) {
          return (
            <p key={index} className="pt-1 font-medium text-foreground">
              {group[1]}
            </p>
          );
        }
        return (
          <p key={index} className="whitespace-pre-wrap">
            {line}
          </p>
        );
      })}
    </div>
  );
}

export function UpdateDialog({ open, onOpenChange, status, onAvailableChange }: UpdateDialogProps) {
  const { t, i18n } = useTranslation();
  const [release, setRelease] = useState<Release | null>(null);
  const [phase, setPhase] = useState<Phase>("checking");
  const [error, setError] = useState<string | null>(null);
  const [progress, setProgress] = useState<UpdateProgress | null>(null);
  /** Set while this window backs out, so the failure the cancel causes is not shown. */
  const cancelled = useRef(false);
  /** An install is running; reopening the dialog must not check over it. */
  const installing = useRef(false);

  /** Percent downloaded, or null when the server never announced a length. */
  const percent =
    progress && progress.total > 0
      ? Math.min(100, Math.round((progress.downloaded / progress.total) * 100))
      : null;

  const check = useCallback(() => {
    setPhase("checking");
    setError(null);
    return checkForUpdate(i18n.language)
      .then((found) => {
        setRelease(found);
        onAvailableChange(found !== null);
      })
      .catch((reason: unknown) => setError(String(reason)))
      .finally(() => setPhase("ready"));
  }, [onAvailableChange, i18n.language]);

  // Re-checked on every open rather than reusing the startup result: the
  // releases page is the thing being asked about, and it may have moved on.
  // An install already running keeps its own phase, so reopening the dialog
  // goes back to its progress and its cancel button rather than a new check.
  useEffect(() => {
    if (open && !installing.current) void check();
  }, [open, check]);

  const install = () => {
    void runInstall();
  };

  const runInstall = async () => {
    installing.current = true;
    cancelled.current = false;
    setPhase("installing");
    setError(null);
    setProgress(null);
    // Listened for before the command is invoked: the first chunks can land
    // before its promise resolves, and a listener added afterwards misses them.
    const stopListening = await onUpdateProgress(setProgress).catch(() => () => {});
    try {
      await installUpdate();
      if (cancelled.current) {
        setPhase("ready");
        return;
      }
      setPhase("restarting");
      // The app is about to exit, so this never resolves; a failure here is not
      // worth reporting, since there is no longer a window to report it in.
      void restartToApply().catch(() => {});
    } catch (reason: unknown) {
      setPhase("ready");
      if (!cancelled.current) setError(String(reason));
    } finally {
      installing.current = false;
      stopListening();
    }
  };

  const cancelInstall = () => {
    cancelled.current = true;
    void cancelUpdate().catch(() => {});
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader>
          <DialogTitle className="text-sm">{t("update.title")}</DialogTitle>
          <DialogDescription className="text-xs">
            {status ? `SheetLens ${status.version}` : "SheetLens"}
          </DialogDescription>
        </DialogHeader>

        {phase === "checking" && (
          <p className="text-xs text-muted-foreground">{t("update.checking")}</p>
        )}

        {phase !== "checking" && release && (
          <div className="space-y-2">
            <p className="text-xs">
              <Trans
                i18nKey="update.available"
                values={{ version: release.version }}
                components={{ b: <span className="font-medium" /> }}
              />
            </p>
            {release.notes && <Notes text={release.notes} />}
          </div>
        )}

        {phase === "ready" && !release && !error && (
          <p className="text-xs text-muted-foreground">{t("update.latest")}</p>
        )}

        {phase === "installing" && (
          <div className="space-y-1.5">
            <p className="text-xs text-muted-foreground">
              {t("update.installing")}
              {percent !== null && ` ${percent}%`}
            </p>
            {percent !== null && (
              <div
                role="progressbar"
                aria-valuemin={0}
                aria-valuemax={100}
                aria-valuenow={percent}
                aria-label={t("update.progress")}
                className="h-1.5 w-full overflow-hidden rounded-full bg-muted"
              >
                <div
                  className="h-full rounded-full bg-primary transition-[width] duration-150"
                  style={{ width: `${percent}%` }}
                />
              </div>
            )}
          </div>
        )}

        {phase === "restarting" && (
          <p className="text-xs text-muted-foreground">{t("update.restarting")}</p>
        )}

        {error && (
          <p className="rounded border border-destructive/40 bg-destructive/10 p-2 text-[11px] text-destructive">
            {error}
          </p>
        )}

        <DialogFooter>
          {phase === "installing" && (
            <Button size="sm" variant="outline" className="h-7 text-xs" onClick={cancelInstall}>
              {t("update.cancel")}
            </Button>
          )}
          {phase === "ready" && release && (
            <Button size="sm" className="h-7 gap-1.5 text-xs" onClick={install}>
              <Download className="size-3.5" />
              {t("update.install")}
            </Button>
          )}
          {phase === "ready" && !release && (
            <Button
              size="sm"
              variant="outline"
              className="h-7 text-xs"
              onClick={() => void check()}
            >
              {t("update.checkAgain")}
            </Button>
          )}
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
