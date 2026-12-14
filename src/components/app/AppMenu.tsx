import {
  CircleHelp,
  Eye,
  File,
  FolderOpen,
  FolderTree,
  House,
  Keyboard,
  Menu,
  PanelBottom,
  PanelLeft,
  X,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Hint } from "@/components/shared/Hint";
import {
  DropdownMenu,
  DropdownMenuCheckboxItem,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuSeparator,
  DropdownMenuShortcut,
  DropdownMenuSub,
  DropdownMenuSubContent,
  DropdownMenuSubTrigger,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { fileName, RECENT_SHOWN } from "@/lib/data/recent";

/**
 * The width of the columns that hold workbook names, and of their "More"
 * submenu.
 *
 * A menu is as wide as its trigger by default, and this trigger is the word
 * "ファイル" — far too narrow for a workbook's name, so every one of them came
 * out with an ellipsis. It takes the width of the longest name instead, up to a
 * quarter of the window: a name long enough to need more than that is one whose
 * tail nobody reads anyway, and a menu half the screen wide is worse than a
 * shortened name.
 *
 * The cap is the window rather than Radix's own `content-available-width`,
 * which is measured against the box the menu hangs off rather than the screen:
 * on a submenu it resolves to the parent menu's width — far more than the room
 * actually left to the right of it — so it capped nothing at all and let a long
 * name run off the edge.
 */
const MENU_WIDTH = "w-max min-w-52 max-w-[25vw]";

interface AppMenuProps {
  onOpen: () => void;
  hasWorkbook: boolean;
  /** Newest first. The menu shows the first few and puts the rest under More. */
  recentFiles: string[];
  /** Those of them the last attempt to open failed on, which are shown greyed. */
  missingFiles: string[];
  onOpenRecent: (path: string) => void;
  onForgetRecent: (path: string) => void;
  onClearRecents: () => void;
  onCloseWorkbook: () => void;
  /** Which of the three workbook panels the window shows. */
  fileTreeOpen: boolean;
  onToggleFileTree: () => void;
  sidebarOpen: boolean;
  onToggleSidebar: () => void;
  sheetTabsOpen: boolean;
  onToggleSheetTabs: () => void;
  /** The start page's sidebar tree; its switch is separate from the workbook's. */
  welcomeTreeOpen: boolean;
  onToggleWelcomeTree: () => void;
  /** Opens the keyboard-shortcut reference. */
  onShowShortcuts: () => void;
}

/**
 * The app menu, at the head of the tab strip: one button where the top bar
 * used to be. Its first level is a short column of headings — File, View,
 * Help — each with a chevron that opens the entries behind it, which is how
 * WPS folds its menu bar behind one button. The settings page lives at the
 * foot of the start page's sidebar, as WPS keeps its own account strip there.
 */
export function AppMenu({
  onOpen,
  hasWorkbook,
  recentFiles,
  missingFiles,
  onOpenRecent,
  onForgetRecent,
  onClearRecents,
  onCloseWorkbook,
  fileTreeOpen,
  onToggleFileTree,
  sidebarOpen,
  onToggleSidebar,
  sheetTabsOpen,
  onToggleSheetTabs,
  welcomeTreeOpen,
  onToggleWelcomeTree,
  onShowShortcuts,
}: AppMenuProps) {
  const { t } = useTranslation();

  const missing = new Set(missingFiles);
  const recent = (paths: string[]) =>
    paths.map((path) => (
      <DropdownMenuItem key={path} className="text-xs" onSelect={() => onOpenRecent(path)}>
        <span
          // Greyed, but not disabled: a file that has gone is often a file that
          // is coming back, and a click is how it gets another try.
          className={missing.has(path) ? "truncate text-muted-foreground" : "truncate"}
          title={missing.has(path) ? t("toolbar.missing", { path }) : path}
        >
          {fileName(path)}
        </span>
        {/* Swallows the pointer so taking an entry out is not also opening it,
            and so the menu stays up to take out another. */}
        <Hint label={t("toolbar.forget", { name: fileName(path) })}>
          <button
            type="button"
            aria-label={t("toolbar.forget", { name: fileName(path) })}
            onPointerDown={(event) => {
              event.preventDefault();
              event.stopPropagation();
            }}
            onPointerUp={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              onForgetRecent(path);
            }}
            className="ml-auto shrink-0 rounded-sm p-0.5 opacity-0 transition-opacity group-hover/dropdown-menu-item:opacity-60 group-data-[highlighted]/dropdown-menu-item:opacity-60 group-focus/dropdown-menu-item:opacity-60 hover:bg-accent hover:text-foreground"
          >
            <X className="size-3" />
          </button>
        </Hint>
      </DropdownMenuItem>
    ));

  return (
    <DropdownMenu>
      <Hint label={t("toolbar.menu")}>
        <DropdownMenuTrigger asChild>
          <button
            type="button"
            aria-label={t("toolbar.menu")}
            className="relative flex shrink-0 items-center border-r border-border px-2 text-muted-foreground hover:bg-accent/40 hover:text-foreground data-[state=open]:bg-accent/40 data-[state=open]:text-foreground"
          >
            <Menu className="size-3.5" />
          </button>
        </DropdownMenuTrigger>
      </Hint>
      <DropdownMenuContent align="start" className="min-w-40">
        {/* Everything in File is about the workbook as a whole rather than about
            where the cursor is, which is why none of it lives in the grid's own
            menus. */}
        <DropdownMenuSub>
          <DropdownMenuSubTrigger className="text-xs" icon={<File />}>
            {t("toolbar.file")}
          </DropdownMenuSubTrigger>
          <DropdownMenuSubContent className={MENU_WIDTH}>
            <DropdownMenuItem className="text-xs" icon={<FolderOpen />} onSelect={onOpen}>
              {t("toolbar.open")}
              <DropdownMenuShortcut>Ctrl+O</DropdownMenuShortcut>
            </DropdownMenuItem>

            {/* Only when there is something to list: an empty stretch between
                two rules reads as a menu that failed to load. "More" in turn
                only earns its chevron once its submenu would hold anything. */}
            {recentFiles.length > 0 && (
              <>
                <DropdownMenuSeparator />
                {recent(recentFiles.slice(0, RECENT_SHOWN))}
                {recentFiles.length > RECENT_SHOWN && (
                  <DropdownMenuSub>
                    <DropdownMenuSubTrigger className="text-xs">
                      {t("toolbar.more")}
                    </DropdownMenuSubTrigger>
                    <DropdownMenuSubContent className={MENU_WIDTH}>
                      {recent(recentFiles.slice(RECENT_SHOWN))}
                    </DropdownMenuSubContent>
                  </DropdownMenuSub>
                )}
                <DropdownMenuSeparator />
                <DropdownMenuItem className="text-xs" onSelect={onClearRecents}>
                  {t("toolbar.clearRecent")}
                </DropdownMenuItem>
              </>
            )}

            <DropdownMenuSeparator />
            <DropdownMenuItem
              className="text-xs"
              disabled={!hasWorkbook}
              onSelect={onCloseWorkbook}
            >
              {t("toolbar.close")}
              <DropdownMenuShortcut>Ctrl+W</DropdownMenuShortcut>
            </DropdownMenuItem>
          </DropdownMenuSubContent>
        </DropdownMenuSub>

        {/* Each View entry is a panel, ticked while it shows. The panels a
            screen does not draw are greyed. The start page's tree is a switch
            of its own, so it sits under its own heading. */}
        <DropdownMenuSub>
          <DropdownMenuSubTrigger className="text-xs" icon={<Eye />}>
            {t("toolbar.view")}
          </DropdownMenuSubTrigger>
          <DropdownMenuSubContent className="min-w-44">
            <DropdownMenuCheckboxItem
              className="text-xs"
              checked={fileTreeOpen}
              disabled={!hasWorkbook}
              onCheckedChange={onToggleFileTree}
            >
              <FolderTree />
              {t("toolbar.fileTree")}
              <DropdownMenuShortcut>Ctrl+Shift+E</DropdownMenuShortcut>
            </DropdownMenuCheckboxItem>
            <DropdownMenuCheckboxItem
              className="text-xs"
              checked={sidebarOpen}
              disabled={!hasWorkbook}
              onCheckedChange={onToggleSidebar}
            >
              <PanelLeft />
              {t("toolbar.sheetList")}
            </DropdownMenuCheckboxItem>
            <DropdownMenuCheckboxItem
              className="text-xs"
              checked={sheetTabsOpen}
              disabled={!hasWorkbook}
              onCheckedChange={onToggleSheetTabs}
            >
              <PanelBottom />
              {t("toolbar.sheetTabs")}
            </DropdownMenuCheckboxItem>
            <DropdownMenuSeparator />
            <DropdownMenuLabel className="text-[10px]">{t("toolbar.home")}</DropdownMenuLabel>
            <DropdownMenuCheckboxItem
              className="text-xs"
              checked={welcomeTreeOpen}
              onCheckedChange={onToggleWelcomeTree}
            >
              <House />
              {t("toolbar.fileTree")}
            </DropdownMenuCheckboxItem>
          </DropdownMenuSubContent>
        </DropdownMenuSub>

        <DropdownMenuSub>
          <DropdownMenuSubTrigger className="text-xs" icon={<CircleHelp />}>
            {t("toolbar.help")}
          </DropdownMenuSubTrigger>
          <DropdownMenuSubContent className="min-w-44">
            <DropdownMenuItem className="text-xs" icon={<Keyboard />} onSelect={onShowShortcuts}>
              {t("shortcuts.title")}
            </DropdownMenuItem>
          </DropdownMenuSubContent>
        </DropdownMenuSub>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}
