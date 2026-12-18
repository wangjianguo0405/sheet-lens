import { useCallback, useEffect, useState, type ReactNode } from "react";
import { openUrl } from "@tauri-apps/plugin-opener";
import {
  ChevronDown,
  Download,
  ExternalLink,
  History,
  Info,
  RefreshCw,
  RotateCw,
  SlidersHorizontal,
  Star,
} from "lucide-react";
import { Trans, useTranslation } from "react-i18next";

import { ReleaseNotes } from "@/components/shared/ReleaseNotes";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogTitle } from "@/components/ui/dialog";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuRadioGroup,
  DropdownMenuRadioItem,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import type { AppUpdater } from "@/hooks/app/useAppUpdater";
import { isNewerVersion, listReleases, type ReleaseNote } from "@/lib/data/update";
import { UPDATE_INTERVAL_HOURS, type UpdatePreferences } from "@/lib/ui/autoUpdate";
import { LOCALES, setLocale, type Locale } from "@/lib/ui/i18n";
import { cn } from "@/lib/ui/utils";

/** The project's home, opened from the About page and the changelog. */
const GITHUB_URL = "https://github.com/wangjianguo0405/sheet-lens";
const RELEASES_URL = `${GITHUB_URL}/releases`;

export type SettingsSection = "general" | "changelog" | "about";

export interface SettingsDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  /** The section to show when the page opens, from whichever button asked for it. */
  initialSection?: SettingsSection;
  updater: AppUpdater;
  /** How updates are checked and downloaded in the background, and the switches for it. */
  updatePreferences: UpdatePreferences;
  onChangeUpdatePreferences: (preferences: UpdatePreferences) => void;
}

/**
 * The app's own settings, opened from the menu: a column of sections on the
 * left and the chosen section's rows on the right, the way WPS keeps its own.
 * Nothing here writes to a workbook — these are the window's preferences.
 */
export function SettingsDialog({
  open,
  onOpenChange,
  initialSection = "general",
  updater,
  updatePreferences,
  onChangeUpdatePreferences,
}: SettingsDialogProps) {
  const { t, i18n } = useTranslation();
  const [section, setSection] = useState<SettingsSection>("general");
  const version = updater.status?.version ?? null;
  const canUpdate = Boolean(updater.status?.channel);
  const {
    release,
    downloaded,
    phase,
    progress,
    checked,
    error,
    checkUpdates,
    downloadUpdate,
    cancelDownload,
    installUpdate,
  } = updater;

  useEffect(() => {
    if (open) setSection(initialSection);
  }, [open, initialSection]);
  /** The changelog, fetched once its page is first opened. */
  const [releases, setReleases] = useState<ReleaseNote[] | null>(null);
  const [releasesError, setReleasesError] = useState<string | null>(null);
  const [loadingReleases, setLoadingReleases] = useState(false);
  /** The release whose notes are open; the newest opens itself. */
  const [openedRelease, setOpenedRelease] = useState<string | null>(null);

  const loadReleases = useCallback(() => {
    setLoadingReleases(true);
    setReleasesError(null);
    listReleases()
      .then((rows) => {
        setReleases(rows);
        setOpenedRelease((current) => current ?? rows[0]?.version ?? null);
      })
      .catch((reason: unknown) => setReleasesError(String(reason)))
      .finally(() => setLoadingReleases(false));
  }, []);

  useEffect(() => {
    if (open && section === "changelog" && releases === null && !loadingReleases) loadReleases();
  }, [open, section, releases, loadingReleases, loadReleases]);

  const sections: { key: SettingsSection; icon: ReactNode }[] = [
    { key: "general", icon: <SlidersHorizontal className="size-3.5" /> },
    { key: "changelog", icon: <History className="size-3.5" /> },
    { key: "about", icon: <Info className="size-3.5" /> },
  ];

  const dateFormat = new Intl.DateTimeFormat(i18n.language, { dateStyle: "medium" });
  const openReleasesPage = () => {
    void openUrl(RELEASES_URL).catch(() => {});
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="gap-0 overflow-hidden p-0 sm:max-w-3xl">
        <DialogTitle className="sr-only">{t("settings.title")}</DialogTitle>
        <div className="flex h-[32rem]">
          <aside className="flex w-48 shrink-0 flex-col gap-0.5 border-r border-border bg-muted/30 p-2">
            <span className="px-2 pt-1 pb-2 text-base font-semibold">{t("settings.title")}</span>
            {sections.map(({ key, icon }) => (
              <button
                key={key}
                type="button"
                onClick={() => setSection(key)}
                className={cn(
                  "flex items-center gap-2 rounded-sm px-2 py-1.5 text-left text-sm transition-colors",
                  section === key
                    ? "bg-accent font-medium text-foreground"
                    : "text-muted-foreground hover:bg-accent/60",
                )}
              >
                {icon}
                {t(`settings.${key}`)}
              </button>
            ))}
          </aside>

          <div className="min-w-0 flex-1 overflow-y-auto p-7">
            {section === "general" ? (
              <div className="space-y-5">
                <h3 className="text-base font-semibold">{t("settings.general")}</h3>
                <div className="flex items-center justify-between gap-3 border-b border-border pb-4">
                  <span className="text-sm">{t("toolbar.language")}</span>
                  <DropdownMenu>
                    <DropdownMenuTrigger asChild>
                      <Button size="sm" variant="outline" className="h-8 gap-1.5 text-sm">
                        {t(`language.${i18n.language as Locale}`)}
                        <ChevronDown className="size-3.5 opacity-60" />
                      </Button>
                    </DropdownMenuTrigger>
                    <DropdownMenuContent align="end" className="min-w-36">
                      <DropdownMenuRadioGroup
                        value={i18n.language}
                        onValueChange={(value) => setLocale(value as Locale)}
                      >
                        {LOCALES.map((locale) => (
                          <DropdownMenuRadioItem key={locale} value={locale} className="text-sm">
                            {t(`language.${locale}`)}
                          </DropdownMenuRadioItem>
                        ))}
                      </DropdownMenuRadioGroup>
                    </DropdownMenuContent>
                  </DropdownMenu>
                </div>
              </div>
            ) : section === "changelog" ? (
              <div className="flex h-full flex-col gap-4">
                <div className="flex items-start justify-between gap-3">
                  <div className="min-w-0">
                    <h3 className="text-base font-semibold">{t("settings.changelog")}</h3>
                    <p className="mt-0.5 text-xs text-muted-foreground">
                      {t("settings.changelogHint")}
                    </p>
                  </div>
                  <div className="flex shrink-0 items-center gap-2">
                    <Button
                      size="sm"
                      variant="outline"
                      className="h-8 gap-1.5 text-sm"
                      disabled={
                        phase === "checking" || phase === "downloading" || phase === "installing"
                      }
                      onClick={() => {
                        if (canUpdate) {
                          void checkUpdates();
                          loadReleases();
                        } else {
                          openReleasesPage();
                        }
                      }}
                    >
                      <RefreshCw
                        className={cn("size-3.5", phase === "checking" && "animate-spin")}
                      />
                      {t("toolbar.checkUpdates")}
                    </Button>
                    <Button
                      size="sm"
                      variant="outline"
                      className="h-8 gap-1.5 text-sm"
                      onClick={openReleasesPage}
                    >
                      <ExternalLink className="size-3.5" />
                      {t("settings.viewOnGithub")}
                    </Button>
                    <Button
                      size="sm"
                      variant="ghost"
                      className="size-8 p-0"
                      aria-label={t("settings.refresh")}
                      onClick={loadReleases}
                    >
                      <RotateCw className={cn("size-3.5", loadingReleases && "animate-spin")} />
                    </Button>
                  </div>
                </div>

                {canUpdate && (
                  <div className="rounded-md border border-border bg-muted/30 px-3 py-2">
                    {phase === "checking" ? (
                      <p className="text-xs text-muted-foreground">{t("update.checking")}</p>
                    ) : downloaded ? (
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between gap-3">
                          <span className="text-xs">
                            {phase === "installing"
                              ? t("update.installing")
                              : phase === "restarting"
                                ? t("update.restarting")
                                : t("update.downloaded", { version: downloaded.version })}
                          </span>
                          <Button
                            size="sm"
                            className="h-8 shrink-0 gap-1.5 text-xs"
                            disabled={phase === "installing" || phase === "restarting"}
                            onClick={() => void installUpdate()}
                          >
                            <Download className="size-3.5" />
                            {t("update.restartInstall")}
                          </Button>
                        </div>
                        {error && <p className="text-xs text-destructive">{error}</p>}
                      </div>
                    ) : phase === "downloading" ? (
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between gap-3">
                          <span className="text-xs">
                            {t("update.downloading", { version: release?.version ?? "" })}
                            {progress !== null && ` ${progress}%`}
                          </span>
                          <Button
                            size="sm"
                            variant="outline"
                            className="h-7 shrink-0 text-xs"
                            onClick={() => void cancelDownload()}
                          >
                            {t("update.cancel")}
                          </Button>
                        </div>
                        {progress !== null && (
                          <div
                            role="progressbar"
                            aria-valuemin={0}
                            aria-valuemax={100}
                            aria-valuenow={progress}
                            aria-label={t("update.progress")}
                            className="h-1.5 w-full overflow-hidden rounded-full bg-muted"
                          >
                            <div
                              className="h-full bg-primary transition-[width] duration-150"
                              style={{ width: `${progress}%` }}
                            />
                          </div>
                        )}
                      </div>
                    ) : release ? (
                      <div className="space-y-1.5">
                        <div className="flex items-center justify-between gap-3">
                          <span className="text-xs">
                            <Trans
                              i18nKey="update.available"
                              values={{ version: release.version }}
                              components={{ b: <span className="font-medium" /> }}
                            />
                          </span>
                          <Button
                            size="sm"
                            className="h-8 shrink-0 gap-1.5 text-xs"
                            onClick={() => void downloadUpdate()}
                          >
                            <Download className="size-3.5" />
                            {t("update.download")}
                          </Button>
                        </div>
                        {error && <p className="text-xs text-destructive">{error}</p>}
                      </div>
                    ) : error ? (
                      <p className="text-xs text-destructive">{error}</p>
                    ) : checked ? (
                      <p className="text-xs text-muted-foreground">{t("update.latest")}</p>
                    ) : (
                      <p className="text-xs text-muted-foreground">{t("update.notChecked")}</p>
                    )}
                  </div>
                )}

                <div className="divide-y divide-border rounded-md border border-border">
                  <div className="flex items-start justify-between gap-6 px-3 py-2">
                    <div className="min-w-0">
                      <div className="text-xs">{t("settings.autoCheck")}</div>
                      <p className="mt-0.5 text-[11px] leading-snug text-muted-foreground">
                        {t("settings.autoCheckHint")}
                      </p>
                    </div>
                    <Switch
                      checked={updatePreferences.check}
                      onChange={(on) =>
                        onChangeUpdatePreferences({ ...updatePreferences, check: on })
                      }
                      label={t("settings.autoCheck")}
                    />
                  </div>
                  <div className="flex items-center justify-between gap-6 px-3 py-2">
                    <span
                      className={cn("text-xs", !updatePreferences.check && "text-muted-foreground")}
                    >
                      {t("settings.checkInterval")}
                    </span>
                    <DropdownMenu>
                      <DropdownMenuTrigger asChild>
                        <Button
                          size="sm"
                          variant="outline"
                          className="h-7 gap-1.5 text-xs"
                          disabled={!updatePreferences.check}
                        >
                          {t("settings.everyHours", { count: updatePreferences.intervalHours })}
                          <ChevronDown className="size-3 opacity-60" />
                        </Button>
                      </DropdownMenuTrigger>
                      <DropdownMenuContent align="end" className="min-w-32">
                        <DropdownMenuRadioGroup
                          value={String(updatePreferences.intervalHours)}
                          onValueChange={(value) =>
                            onChangeUpdatePreferences({
                              ...updatePreferences,
                              intervalHours: Number(value),
                            })
                          }
                        >
                          {UPDATE_INTERVAL_HOURS.map((hours) => (
                            <DropdownMenuRadioItem
                              key={hours}
                              value={String(hours)}
                              className="text-xs"
                            >
                              {t("settings.everyHours", { count: hours })}
                            </DropdownMenuRadioItem>
                          ))}
                        </DropdownMenuRadioGroup>
                      </DropdownMenuContent>
                    </DropdownMenu>
                  </div>
                  <div className="flex items-start justify-between gap-6 px-3 py-2">
                    <div className="min-w-0">
                      <div className="text-xs">{t("settings.autoDownload")}</div>
                      <p className="mt-0.5 text-[11px] leading-snug text-muted-foreground">
                        {t("settings.autoDownloadHint")}
                      </p>
                    </div>
                    <Switch
                      checked={updatePreferences.download}
                      onChange={(on) =>
                        onChangeUpdatePreferences({ ...updatePreferences, download: on })
                      }
                      label={t("settings.autoDownload")}
                    />
                  </div>
                </div>

                <div className="min-h-0 flex-1 space-y-2 overflow-y-auto pr-1">
                  {releasesError && <p className="text-xs text-destructive">{releasesError}</p>}
                  {!releases && !releasesError && (
                    <p className="text-xs text-muted-foreground">…</p>
                  )}
                  {(releases ?? []).map((release, index) => {
                    const expanded = openedRelease === release.version;
                    const isNew = version ? isNewerVersion(release.version, version) : index === 0;
                    const isCurrent = version !== null && release.version === version;
                    return (
                      <div key={release.version} className="rounded-md border border-border">
                        <button
                          type="button"
                          onClick={() => setOpenedRelease(expanded ? null : release.version)}
                          className="flex w-full items-center gap-2 px-3 py-2 text-left text-sm"
                        >
                          <ChevronDown
                            className={cn(
                              "size-3.5 shrink-0 text-muted-foreground transition-transform",
                              !expanded && "-rotate-90",
                            )}
                          />
                          <span className="font-medium">{release.version}</span>
                          {isNew && (
                            <span className="rounded-full bg-[#107C41] px-1.5 py-0.5 text-[10px] font-semibold text-white">
                              {t("settings.new")}
                            </span>
                          )}
                          {isCurrent && (
                            <span className="rounded-full border border-border px-1.5 py-0.5 text-[10px] text-muted-foreground">
                              {t("settings.current")}
                            </span>
                          )}
                          {release.published && (
                            <span className="ml-auto text-xs text-muted-foreground">
                              {t("settings.published", {
                                date: dateFormat.format(new Date(release.published)),
                              })}
                            </span>
                          )}
                        </button>
                        {expanded && (
                          <div className="px-3 pb-3">
                            {release.notes ? (
                              <ReleaseNotes text={release.notes} />
                            ) : (
                              <p className="text-xs text-muted-foreground">—</p>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            ) : (
              <div className="space-y-5">
                <h3 className="text-base font-semibold">{t("settings.about")}</h3>
                <div className="flex items-center justify-between gap-3 border-b border-border pb-4 text-sm">
                  <span>{t("settings.version")}</span>
                  <span className="text-muted-foreground">{version ?? "—"}</span>
                </div>

                <div className="flex items-center justify-between gap-3 text-sm">
                  <span>{t("settings.openSource")}</span>
                  <div className="flex min-w-0 items-center gap-2">
                    <span className="truncate text-muted-foreground">
                      github.com/wangjianguo0405/sheet-lens
                    </span>
                    <Button
                      size="sm"
                      variant="outline"
                      className="h-8 shrink-0 gap-1.5 text-sm"
                      onClick={() => {
                        void openUrl(GITHUB_URL).catch(() => {});
                      }}
                    >
                      <Star className="size-4" />
                      {t("settings.starOnGithub")}
                    </Button>
                  </div>
                </div>
              </div>
            )}
          </div>
        </div>
      </DialogContent>
    </Dialog>
  );
}

/** An iOS-style switch: the track fills in when on, the knob slides right. */
function Switch({
  checked,
  onChange,
  label,
}: {
  checked: boolean;
  onChange: (on: boolean) => void;
  label: string;
}) {
  return (
    <button
      type="button"
      role="switch"
      aria-checked={checked}
      aria-label={label}
      onClick={() => onChange(!checked)}
      className={cn(
        "relative h-5 w-9 shrink-0 rounded-full transition-colors",
        checked ? "bg-[#107C41]" : "bg-muted-foreground/30",
      )}
    >
      <span
        className={cn(
          "absolute top-0.5 size-4 rounded-full bg-white shadow transition-[left]",
          checked ? "left-[18px]" : "left-0.5",
        )}
      />
    </button>
  );
}
