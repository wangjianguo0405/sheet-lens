import { GoToDialog } from "@/components/dialogs/GoToDialog";
import { SettingsDialog } from "@/components/dialogs/SettingsDialog";
import { ShortcutsDialog } from "@/components/dialogs/ShortcutsDialog";
import { UnhideDialog, type UnhideAnchor } from "@/components/dialogs/UnhideDialog";
import { UpdateDialog } from "@/components/dialogs/UpdateDialog";
import type { Target } from "@/lib/core/column";
import type { UpdateStatus } from "@/lib/data/update";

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

  updateOpen: boolean;
  setUpdateOpen: (open: boolean) => void;
  update: UpdateStatus | null;
  setUpdateAvailable: (available: boolean) => void;

  settingsOpen: boolean;
  setSettingsOpen: (open: boolean) => void;
  /** Whether the update channel is asked by itself, and the switch for it. */
  autoUpdate: boolean;
  onToggleAutoUpdate: (on: boolean) => void;

  shortcutsOpen: boolean;
  setShortcutsOpen: (open: boolean) => void;
}

/**
 * The window's own dialogs, mounted once and opened from wherever asks for
 * them: Go To, the sheet Unhide list, the update check, the settings page and
 * the keyboard shortcuts.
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
  updateOpen,
  setUpdateOpen,
  update,
  setUpdateAvailable,
  settingsOpen,
  setSettingsOpen,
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

      <UpdateDialog
        open={updateOpen}
        onOpenChange={setUpdateOpen}
        status={update}
        onAvailableChange={setUpdateAvailable}
      />

      <SettingsDialog
        open={settingsOpen}
        onOpenChange={setSettingsOpen}
        version={update?.version ?? null}
        canUpdate={Boolean(update?.channel)}
        autoUpdate={autoUpdate}
        onToggleAutoUpdate={onToggleAutoUpdate}
        onShowUpdate={() => {
          setSettingsOpen(false);
          setUpdateOpen(true);
        }}
      />

      <ShortcutsDialog open={shortcutsOpen} onOpenChange={setShortcutsOpen} />
    </>
  );
}
