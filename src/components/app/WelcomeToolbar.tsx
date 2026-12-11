import { FolderOpen, Grid2x2, List, Rows3, Search, X } from "lucide-react";
import { useTranslation } from "react-i18next";

import { Hint } from "@/components/shared/Hint";
import { Button } from "@/components/ui/button";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuRadioGroup,
  DropdownMenuRadioItem,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Input } from "@/components/ui/input";
import { HOME_VIEW_MENU, viewMenuOf, type HomeView, type HomeViewMenu } from "@/lib/ui/homeView";
import { cn } from "@/lib/ui/utils";

const VIEW_LABELS = {
  details: "welcome.viewDetails",
  list: "welcome.viewList",
  small: "welcome.viewSmall",
  medium: "welcome.viewMedium",
  large: "welcome.viewLarge",
} as const satisfies Record<HomeViewMenu, string>;

/** The search, the open button, the format tabs and the view menu above the table. */
export function WelcomeToolbar({
  query,
  onQuery,
  onOpen,
  error,
  category,
  onCategory,
  count,
  inFolder,
  view,
  onView,
}: {
  query: string;
  onQuery: (value: string) => void;
  onOpen: () => void;
  error: string | null;
  /** The tab above the table: everything, or only the workbooks. */
  category: "all" | "sheet";
  onCategory: (value: "all" | "sheet") => void;
  /** How many rows the table shows, said beside the tabs. */
  count: number;
  /** Whether a folder is being browsed, which changes what the count calls them. */
  inFolder: boolean;
  view: HomeView;
  onView: (view: HomeView) => void;
}) {
  const { t } = useTranslation();

  return (
    <>
      <div className="flex items-center gap-2">
        <div className="relative w-full max-w-sm">
          <Search className="pointer-events-none absolute top-1/2 left-1.5 size-3 -translate-y-1/2 text-muted-foreground" />
          <Input
            value={query}
            onChange={(event) => onQuery(event.target.value)}
            placeholder={t("welcome.searchFiles")}
            aria-label={t("welcome.searchFiles")}
            className="h-7 pr-7 pl-6 text-xs"
          />
          {query && (
            <button
              type="button"
              aria-label={t("welcome.clearSearch")}
              onClick={() => onQuery("")}
              className="absolute top-1/2 right-1 -translate-y-1/2 rounded-sm p-0.5 text-muted-foreground hover:bg-accent hover:text-foreground"
            >
              <X className="size-3" />
            </button>
          )}
        </div>
        <Button size="sm" className="ml-auto h-7 gap-1.5 text-xs" onClick={onOpen}>
          <FolderOpen className="size-3.5" />
          {t("welcome.open")}
        </Button>
      </div>

      {error && (
        <p className="mt-2 max-w-md rounded-sm bg-destructive/10 px-2 py-1 text-[11px] text-destructive">
          {error}
        </p>
      )}

      <div className="mt-4 flex flex-wrap items-center gap-1">
        {(["all", "sheet"] as const).map((value) => (
          <button
            key={value}
            type="button"
            onClick={() => onCategory(value)}
            className={cn(
              "rounded-sm px-2 py-1 text-xs transition-colors",
              category === value
                ? "bg-accent/70 font-medium text-foreground"
                : "text-muted-foreground hover:bg-accent/40",
            )}
          >
            {value === "all" ? t("welcome.all") : t("welcome.sheets")}
          </button>
        ))}
        <div className="ml-auto flex items-center gap-1">
          <span className="text-[11px] text-muted-foreground">
            {inFolder ? t("welcome.itemCount", { count }) : t("welcome.fileCount", { count })}
          </span>
          <DropdownMenu>
            <Hint label={t("welcome.view")}>
              <DropdownMenuTrigger asChild>
                <Button
                  size="sm"
                  variant="ghost"
                  className="h-6 w-6 shrink-0 p-0"
                  aria-label={t("welcome.view")}
                >
                  {viewMenuOf(view) === "details" ? (
                    <Rows3 className="size-3.5" />
                  ) : viewMenuOf(view) === "list" ? (
                    <List className="size-3.5" />
                  ) : (
                    <Grid2x2 className="size-3.5" />
                  )}
                </Button>
              </DropdownMenuTrigger>
            </Hint>
            <DropdownMenuContent align="end" className="min-w-40">
              <DropdownMenuRadioGroup
                value={viewMenuOf(view)}
                onValueChange={(value) => onView(value as HomeView)}
              >
                {HOME_VIEW_MENU.map((item) => (
                  <DropdownMenuRadioItem key={item} className="text-xs" value={item}>
                    {t(VIEW_LABELS[item])}
                  </DropdownMenuRadioItem>
                ))}
              </DropdownMenuRadioGroup>
            </DropdownMenuContent>
          </DropdownMenu>
        </div>
      </div>
    </>
  );
}
