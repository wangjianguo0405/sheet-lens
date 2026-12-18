import { useCallback, useEffect, useRef, useState } from "react";

import {
  cancelUpdate,
  checkForUpdate,
  discardDownloadedUpdate,
  downloadUpdate as downloadUpdateCommand,
  getDownloadedUpdate,
  getUpdateDownloadState,
  installUpdate as installUpdateCommand,
  isNewerVersion,
  onUpdateProgress,
  restartToApply,
  updateStatus,
  type DownloadedUpdate,
  type Release,
  type UpdateStatus,
} from "@/lib/data/update";
import type { UpdatePreferences } from "@/lib/ui/autoUpdate";

const POLL_MS = 500;

export type UpdatePhase = "idle" | "checking" | "downloading" | "installing" | "restarting";

interface ActiveDownload {
  attemptId: string;
  version: string;
  automatic: boolean;
}

function newAttemptId(): string {
  return typeof crypto !== "undefined" && "randomUUID" in crypto
    ? crypto.randomUUID()
    : `${Date.now()}-${Math.random().toString(36).slice(2)}`;
}

/**
 * The background update flow: check, download into the cache, then wait for
 * the reader to install and restart. The same split DBX uses — checking and
 * downloading are automatic when the switch is on, installing never is.
 */
export function useAppUpdater(language: string, preferences: UpdatePreferences) {
  const { check: autoCheck, intervalHours, download: autoDownload } = preferences;
  const [status, setStatus] = useState<UpdateStatus | null>(null);
  const [release, setRelease] = useState<Release | null>(null);
  const [downloaded, setDownloaded] = useState<DownloadedUpdate | null>(null);
  const [phase, setPhase] = useState<UpdatePhase>("idle");
  const [progress, setProgress] = useState<number | null>(null);
  const [checked, setChecked] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const generation = useRef(0);
  const autoDownloadRef = useRef(autoDownload);
  autoDownloadRef.current = autoDownload;
  const languageRef = useRef(language);
  languageRef.current = language;
  const statusRef = useRef<UpdateStatus | null>(null);
  const releaseRef = useRef<Release | null>(null);
  const downloadedRef = useRef<DownloadedUpdate | null>(null);
  const active = useRef<ActiveDownload | null>(null);
  const cancelRequested = useRef(false);
  const installing = useRef(false);

  const applyRelease = useCallback((next: Release | null) => {
    releaseRef.current = next;
    setRelease(next);
  }, []);

  const applyDownloaded = useCallback((next: DownloadedUpdate | null) => {
    downloadedRef.current = next;
    setDownloaded(next);
  }, []);

  const startDownload = useCallback(
    async (version: string, automatic: boolean) => {
      if (active.current || installing.current) return;
      const attemptId = newAttemptId();
      active.current = { attemptId, version, automatic };
      cancelRequested.current = false;
      setPhase("downloading");
      setProgress(null);
      setError(null);
      let stop: (() => void) | undefined;
      try {
        stop = await onUpdateProgress((payload) => {
          const current = active.current;
          if (
            !current ||
            payload.attempt_id !== current.attemptId ||
            payload.version !== current.version
          ) {
            return;
          }
          if (payload.total > 0) {
            setProgress(Math.min(100, Math.round((payload.downloaded / payload.total) * 100)));
          }
        }).catch(() => () => {});
        if (!active.current || active.current.attemptId !== attemptId) return;
        const info = await downloadUpdateCommand(version, attemptId);
        if (!active.current || active.current.attemptId !== attemptId) return;
        applyDownloaded(info);
        if (!releaseRef.current || releaseRef.current.version !== info.version) {
          applyRelease({ version: info.version, notes: info.release_notes });
        }
        setProgress(100);
        setPhase("idle");
        setError(null);
      } catch (reason: unknown) {
        if (!active.current || active.current.attemptId !== attemptId) return;
        setProgress(null);
        setPhase("idle");
        const message = String(reason);
        const cancelled = /cancell?ed/i.test(message);
        if (!cancelRequested.current && !cancelled) setError(message);
      } finally {
        stop?.();
        if (active.current?.attemptId === attemptId) active.current = null;
      }
    },
    [applyDownloaded, applyRelease],
  );

  const observeDownload = useCallback(
    async (attemptId: string, version: string) => {
      if (active.current || installing.current) return;
      active.current = { attemptId, version, automatic: true };
      cancelRequested.current = false;
      setPhase("downloading");
      setProgress(null);
      setError(null);
      try {
        for (;;) {
          await new Promise((resolve) => window.setTimeout(resolve, POLL_MS));
          if (!active.current || active.current.attemptId !== attemptId) return;
          const state = await getUpdateDownloadState();
          if (!active.current || active.current.attemptId !== attemptId) return;
          if (state.state === "downloading") {
            if (state.progress && state.progress.total > 0) {
              setProgress(
                Math.min(100, Math.round((state.progress.downloaded / state.progress.total) * 100)),
              );
            }
            continue;
          }
          if (state.state === "ready") {
            applyDownloaded(state.update);
            if (!releaseRef.current) {
              applyRelease({ version: state.update.version, notes: state.update.release_notes });
            }
            setProgress(100);
            setPhase("idle");
            return;
          }
          setProgress(null);
          setPhase("idle");
          return;
        }
      } catch (reason: unknown) {
        if (active.current?.attemptId === attemptId) {
          setProgress(null);
          setPhase("idle");
          const message = String(reason);
          const cancelled = /cancell?ed/i.test(message);
          if (!cancelRequested.current && !cancelled) setError(message);
        }
      } finally {
        if (active.current?.attemptId === attemptId) active.current = null;
      }
    },
    [applyDownloaded, applyRelease],
  );

  const runCheck = useCallback(
    async (manual: boolean) => {
      if (active.current || installing.current) return;
      const token = ++generation.current;
      setPhase("checking");
      if (manual) setError(null);
      try {
        const shared = await getUpdateDownloadState().catch(() => null);
        if (token !== generation.current) return;
        if (shared?.state === "downloading") {
          void observeDownload(shared.attempt_id, shared.version);
          return;
        }
        if (shared?.state === "ready") {
          applyDownloaded(shared.update);
          setProgress(100);
          if (!releaseRef.current || releaseRef.current.version !== shared.update.version) {
            applyRelease({ version: shared.update.version, notes: shared.update.release_notes });
          }
        }
        const found = await checkForUpdate(languageRef.current);
        if (token !== generation.current) return;
        setChecked(true);
        if (!found) {
          applyRelease(null);
          const cached = downloadedRef.current;
          if (
            cached &&
            statusRef.current &&
            !isNewerVersion(cached.version, statusRef.current.version)
          ) {
            applyDownloaded(null);
            setProgress(null);
            void discardDownloadedUpdate(cached.cache_id).catch(() => {});
          }
          setPhase("idle");
          return;
        }
        let cached = downloadedRef.current;
        if (cached && cached.version === found.version) {
          applyRelease(found);
          setPhase("idle");
          return;
        }
        if (cached && isNewerVersion(found.version, cached.version)) {
          applyDownloaded(null);
          setProgress(null);
          await discardDownloadedUpdate(cached.cache_id).catch(() => {});
          cached = null;
        }
        if (cached && isNewerVersion(cached.version, found.version)) {
          applyRelease({ version: cached.version, notes: cached.release_notes });
          setPhase("idle");
          return;
        }
        applyRelease(found);
        if (autoDownloadRef.current) {
          await startDownload(found.version, true);
        } else {
          setPhase("idle");
        }
      } catch (reason: unknown) {
        if (token !== generation.current) return;
        setPhase("idle");
        if (manual) setError(String(reason));
      }
    },
    [applyDownloaded, applyRelease, observeDownload, startDownload],
  );

  useEffect(() => {
    let cancelled = false;
    void updateStatus()
      .then((value) => {
        if (cancelled) return;
        statusRef.current = value;
        setStatus(value);
      })
      .catch(() => {});

    const restore = async () => {
      try {
        const cached = await getDownloadedUpdate();
        if (cancelled || !cached) return;
        if (!downloadedRef.current) {
          applyDownloaded(cached);
          setProgress(100);
          if (!releaseRef.current || releaseRef.current.version !== cached.version) {
            applyRelease({ version: cached.version, notes: cached.release_notes });
          }
        }
      } catch {
        /* a cache that cannot be read is simply no cache */
      }
    };

    void restore().then(() => {
      if (cancelled || !autoCheck) return;
      void runCheck(false);
    });
    return () => {
      cancelled = true;
    };
  }, [autoCheck, language, runCheck, applyDownloaded, applyRelease]);

  useEffect(() => {
    if (!autoCheck) return;
    const timer = window.setInterval(
      () => {
        void runCheck(false);
      },
      intervalHours * 60 * 60 * 1000,
    );
    return () => window.clearInterval(timer);
  }, [autoCheck, intervalHours, runCheck]);

  const cancelDownload = useCallback(async () => {
    const current = active.current;
    if (!current) return;
    cancelRequested.current = true;
    active.current = null;
    await cancelUpdate(current.attemptId).catch(() => {});
    setPhase("idle");
    setProgress(null);
  }, []);

  useEffect(() => {
    if (!autoDownload && active.current?.automatic) void cancelDownload();
  }, [autoDownload, cancelDownload]);

  const checkUpdates = useCallback(async () => {
    await runCheck(true);
  }, [runCheck]);

  const downloadUpdate = useCallback(async () => {
    const target = releaseRef.current;
    if (!target || downloadedRef.current || active.current) return;
    await startDownload(target.version, false);
  }, [startDownload]);

  const installUpdate = useCallback(async () => {
    if (!downloadedRef.current || installing.current) return;
    installing.current = true;
    setPhase("installing");
    setError(null);
    try {
      await installUpdateCommand();
      setPhase("restarting");
      void restartToApply().catch(() => {});
    } catch (reason: unknown) {
      installing.current = false;
      setPhase("idle");
      setError(String(reason));
    }
  }, []);

  return {
    status,
    release,
    downloaded,
    phase,
    progress,
    checked,
    error,
    updateAvailable: Boolean(downloaded || release),
    checkUpdates,
    downloadUpdate,
    cancelDownload,
    installUpdate,
  };
}

export type AppUpdater = ReturnType<typeof useAppUpdater>;
