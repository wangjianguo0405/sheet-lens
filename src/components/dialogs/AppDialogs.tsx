import { GoToDialog } from "@/components/dialogs/GoToDialog";
import { SettingsDialog, type SettingsSection } from "@/components/dialogs/SettingsDialog";
import { ShortcutsDialog } from "@/components/dialogs/ShortcutsDialog";
import { UnhideDialog, type UnhideAnchor } from "@/components/dialogs/UnhideDialog";
import type { Target } from "@/lib/core/column";
import type { AppUpdater } from "@/hooks/app/useAppUpdater";

export interface AppDialogsProps {
  gotoOpen: boolean;
  setGotoOpen: (open: boolean) => void;
  /** The sheets on the strip, for Go To's own list. */
  sheetNames: string[];
  currentSheet: string;
  onGo: (sheet: string, target: Target) => void;

  unhideOpen: boolean;
  setUnhideOpen: (open: boolean) => void;
  hiddenSheets: string[];
  unhideAt: UnhideAnchor | null;
  onUnhide: (names: string[]) => void;

  settingsOpen: boolean;
  setSettingsOpen: (open: boolean) => void;
  /** The section the settings page opens on, from whichever button asked for it. */
  settingsSection: SettingsSection;
  updater: AppUpdater;
  /** Whether updates are checked and downloaded automatically, and the switch for it. */
  autoUpdate: boolean;
  onToggleAutoUpdate: (on: boolean) => void;

  shortcutsOpen: boolean;
  setShortcutsOpen: (open: boolean) => void;
}

/**
 * The window's own dialogs, mounted once and opened from wherever asks for
 * them: Go To, the sheet Unhide list, the settings page and the keyboard
 * shortcuts.
 */
export function AppDialogs({
  gotoOpen,
  setGotoOpen,
  sheetNames,
  currentSheet,
  onGo,
  unhideOpen,
  setUnhideOpen,
  hiddenSheets,
  unhideAt,
  onUnhide,
  settingsOpen,
  setSettingsOpen,
  settingsSection,
  updater,
  autoUpdate,
  onToggleAutoUpdate,
  shortcutsOpen,
  setShortcutsOpen,
}: AppDialogsProps) {
  return (
    <>
      <GoToDialog
        open={gotoOpen}
        onOpenChange={setGotoOpen}
        sheets={sheetNames}
        currentSheet={currentSheet}
        onGo={onGo}
      />

      <UnhideDialog
        open={unhideOpen}
        onOpenChange={setUnhideOpen}
        sheets={hiddenSheets}
        at={unhideAt}
        onUnhide={onUnhide}
      />

      <SettingsDialog
        open={settingsOpen}
        onOpenChange={setSettingsOpen}
        initialSection={settingsSection}
        updater={updater}
        autoUpdate={autoUpdate}
        onToggleAutoUpdate={onToggleAutoUpdate}
      />

      <ShortcutsDialog open={shortcutsOpen} onOpenChange={setShortcutsOpen} />
    </>
  );
}
