import { useCallback, useEffect, useState, type ReactNode } from "react";
import { openUrl } from "@tauri-apps/plugin-opener";
import {
  ChevronDown,
  ExternalLink,
  History,
  Info,
  RefreshCw,
  RotateCw,
  SlidersHorizontal,
  Star,
} from "lucide-react";
import { useTranslation } from "react-i18next";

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
import { listReleases, type ReleaseNote } from "@/lib/data/update";
import { LOCALES, setLocale, type Locale } from "@/lib/ui/i18n";
import { cn } from "@/lib/ui/utils";

/** The project's home, opened from the About page and the changelog. */
const GITHUB_URL = "https://github.com/wangjianguo0405/sheet-lens";
const RELEASES_URL = `${GITHUB_URL}/releases`;

interface SettingsDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  /** The running build, as the backend names it; null when it cannot say. */
  version: string | null;
  /** False for a build that cannot replace itself, which opens the releases page instead. */
  canUpdate: boolean;
  /** Whether the update channel is asked by itself, and the switch for it. */
  autoUpdate: boolean;
  onToggleAutoUpdate: (on: boolean) => void;
  /** Closes this page and opens the update dialog. */
  onShowUpdate: () => void;
}

type Section = "general" | "changelog" | "about";

/**
 * The app's own settings, opened from the menu: a column of sections on the
 * left and the chosen section's rows on the right, the way WPS keeps its own.
 * Nothing here writes to a workbook — these are the window's preferences.
 */
export function SettingsDialog({
  open,
  onOpenChange,
  version,
  canUpdate,
  autoUpdate,
  onToggleAutoUpdate,
  onShowUpdate,
}: SettingsDialogProps) {
  const { t, i18n } = useTranslation();
  const [section, setSection] = useState<Section>("general");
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

  const sections: { key: Section; icon: ReactNode }[] = [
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
        <div className="flex h-[28rem]">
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
                      onClick={() => {
                        if (canUpdate) onShowUpdate();
                        else openReleasesPage();
                      }}
                    >
                      <RefreshCw className="size-3.5" />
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

                <div className="min-h-0 flex-1 space-y-2 overflow-y-auto pr-1">
                  {releasesError && <p className="text-xs text-destructive">{releasesError}</p>}
                  {!releases && !releasesError && (
                    <p className="text-xs text-muted-foreground">…</p>
                  )}
                  {(releases ?? []).map((release, index) => {
                    const expanded = openedRelease === release.version;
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
                          {index === 0 && (
                            <span className="rounded-full bg-[#107C41] px-1.5 py-0.5 text-[10px] font-semibold text-white">
                              {t("settings.new")}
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

                <div className="flex items-start justify-between gap-6 border-b border-border pb-4">
                  <div className="min-w-0">
                    <div className="text-sm">{t("settings.autoCheck")}</div>
                    <p className="mt-0.5 text-xs leading-snug text-muted-foreground">
                      {t("settings.autoCheckHint")}
                    </p>
                  </div>
                  <Switch
                    checked={autoUpdate}
                    onChange={onToggleAutoUpdate}
                    label={t("settings.autoCheck")}
                  />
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
