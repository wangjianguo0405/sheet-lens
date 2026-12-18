import { GoToDialog, type GoToDialogProps } from "@/components/dialogs/GoToDialog";
import { SettingsDialog, type SettingsDialogProps } from "@/components/dialogs/SettingsDialog";
import { ShortcutsDialog, type ShortcutsDialogProps } from "@/components/dialogs/ShortcutsDialog";
import { UnhideDialog, type UnhideDialogProps } from "@/components/dialogs/UnhideDialog";

export interface AppDialogsProps {
  gotoDialog: GoToDialogProps;
  unhideDialog: UnhideDialogProps;
  settingsDialog: SettingsDialogProps;
  shortcutsDialog: ShortcutsDialogProps;
}

/**
 * The window's own dialogs, mounted once and opened from wherever asks for
 * them: Go To, the sheet Unhide list, the settings page and the keyboard
 * shortcuts.
 */
export function AppDialogs({
  gotoDialog,
  unhideDialog,
  settingsDialog,
  shortcutsDialog,
}: AppDialogsProps) {
  return (
    <>
      <GoToDialog {...gotoDialog} />
      <UnhideDialog {...unhideDialog} />
      <SettingsDialog {...settingsDialog} />
      <ShortcutsDialog {...shortcutsDialog} />
    </>
  );
}
