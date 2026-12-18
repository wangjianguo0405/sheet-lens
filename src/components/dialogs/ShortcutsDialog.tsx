import { useEffect, useState } from "react";
import { useTranslation } from "react-i18next";

import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";

/**
 * One key, as a browser's own help would draw it: the parts of a chord each in
 * their own box, so that Ctrl+Home reads as two keys pressed together rather
 * than as one long word.
 */
function Keys({ combo }: { combo: string }) {
  return (
    <span className="flex items-center gap-0.5">
      {combo.split("+").map((part) => (
        <kbd key={part} className="rounded-sm bg-muted px-1 text-[10px]">
          {part}
        </kbd>
      ))}
    </span>
  );
}

/**
 * Every key the app answers to, in the order a reader meets them: the file,
 * then the sheet, then moving around inside it. It used to be printed at the
 * foot of the start page; it lives here so that page can be just about opening
 * a workbook.
 */
export interface ShortcutsDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
}

export function ShortcutsDialog({ open, onOpenChange }: ShortcutsDialogProps) {
  const { t } = useTranslation();
  /** Cleared on every open, so the list always starts whole. */
  const [query, setQuery] = useState("");
  useEffect(() => {
    if (open) setQuery("");
  }, [open]);

  const shortcuts: { keys: string[]; label: string }[] = [
    { keys: ["Ctrl+O"], label: t("shortcuts.open") },
    { keys: ["Ctrl+W"], label: t("shortcuts.close") },
    { keys: ["Ctrl+R"], label: t("shortcuts.reload") },
    { keys: ["Ctrl+Z", "Ctrl+Y"], label: t("shortcuts.undoRedo") },
    { keys: ["Ctrl+Tab", "Ctrl+Shift+Tab"], label: t("shortcuts.workbook") },
    { keys: ["Ctrl+Shift+E"], label: t("shortcuts.fileTree") },
    { keys: ["Ctrl+F"], label: t("shortcuts.search") },
    { keys: ["Ctrl+G", "F5"], label: t("shortcuts.goTo") },
    { keys: ["Ctrl+A"], label: t("shortcuts.selectAll") },
    { keys: ["Shift+Space", "Ctrl+Space"], label: t("shortcuts.rowColumn") },
    { keys: ["Ctrl+C"], label: t("shortcuts.copy") },
    { keys: ["←↑↓→"], label: t("shortcuts.move") },
    { keys: ["Shift+←↑↓→"], label: t("shortcuts.extend") },
    { keys: ["Ctrl+←↑↓→"], label: t("shortcuts.edge") },
    { keys: ["Ctrl+Shift+Home", "Ctrl+Shift+End"], label: t("shortcuts.extendEnds") },
    { keys: ["PageUp", "PageDown"], label: t("shortcuts.page") },
    { keys: ["Alt+PageUp", "Alt+PageDown"], label: t("shortcuts.pageAcross") },
    { keys: ["Enter", "Tab"], label: t("shortcuts.enterTab") },
    { keys: ["Home", "End"], label: t("shortcuts.rowEnds") },
    { keys: ["Ctrl+Home", "Ctrl+End"], label: t("shortcuts.sheetEnds") },
    { keys: ["Ctrl+PageUp", "Ctrl+PageDown"], label: t("shortcuts.sheetStep") },
    { keys: ["Ctrl+B", "Ctrl+I", "Ctrl+U"], label: t("shortcuts.format") },
    { keys: ["Ctrl+Shift+L"], label: t("shortcuts.filter") },
    { keys: ["Esc"], label: t("shortcuts.escape") },
  ];
  // Matched against what the key does and what it is, so "ctrl+b" finds bold.
  const needle = query.trim().toLowerCase();
  const shown = needle
    ? shortcuts.filter(
        ({ keys, label }) =>
          label.toLowerCase().includes(needle) ||
          keys.some((combo) => combo.toLowerCase().includes(needle)),
      )
    : shortcuts;
  // Read down each column and on into the next, as a printed list would be.
  const perColumn = Math.ceil(shown.length / 2);
  const groups = [shown.slice(0, perColumn), shown.slice(perColumn)];

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-2xl">
        <DialogHeader>
          <DialogTitle className="text-sm">{t("shortcuts.title")}</DialogTitle>
          <DialogDescription className="text-xs">{t("shortcuts.description")}</DialogDescription>
        </DialogHeader>
        <Input
          autoFocus
          value={query}
          onChange={(event) => setQuery(event.target.value)}
          placeholder={t("shortcuts.searchShortcuts")}
          aria-label={t("shortcuts.searchShortcuts")}
          className="h-7 text-xs"
        />
        {/* A stable box: the dialog keeps its size while the filter changes
            what is in it, which a height that followed the results did not. */}
        <div className="grid h-72 max-h-[65vh] content-start gap-x-8 gap-y-1 overflow-auto sm:grid-cols-2">
          {shown.length === 0 ? (
            <p className="col-span-full py-6 text-center text-xs text-muted-foreground">
              {t("shortcuts.noMatch")}
            </p>
          ) : (
            groups.map((group, index) => (
              <ul key={index} className="space-y-1">
                {group.map(({ keys, label }) => (
                  <li key={label} className="flex items-baseline gap-3 text-[11px]">
                    <span className="flex w-36 shrink-0 flex-wrap items-center gap-x-1 gap-y-0.5">
                      {keys.map((combo, position) => (
                        <span key={combo} className="flex items-center gap-1">
                          {/* Two keys that do the same thing read as one entry:
                              PageUp or PageDown, Ctrl+Home or Ctrl+End. */}
                          {position > 0 && <span className="text-muted-foreground/60">/</span>}
                          <Keys combo={combo} />
                        </span>
                      ))}
                    </span>
                    <span className="text-muted-foreground">{label}</span>
                  </li>
                ))}
              </ul>
            ))
          )}
        </div>
      </DialogContent>
    </Dialog>
  );
}
