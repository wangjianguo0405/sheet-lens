import { useCallback, useEffect, useRef, useState } from "react";
import type { PaintLayers } from "@/lib/render/gridView";

import type { DataValidation, SheetLayout } from "@/lib/data/excel";
import type { CharRange } from "@/lib/model/formats";
import type { CellPos } from "@/lib/data/excel";
import type { Freeze } from "@/lib/core/gridSplit";
import { spanAt } from "@/lib/core/gridMetrics";
import { activeArea, selectionAnchor, type Selection } from "@/lib/model/selection";
import { validationListItems } from "@/lib/model/validationList";
import type { GridMetrics, SheetLookups, ViewportRefs } from "@/hooks/grid/gridShared";

export interface UseGridEditingOptions {
  path: string;
  /** The sheet on screen, by name. */
  sheet: string;
  selection: Selection;
  layout: SheetLayout | null;
  lookups: Pick<SheetLookups, "cellAt" | "mergeAt">;
  metrics: GridMetrics;
  freeze: Freeze;
  viewport: ViewportRefs;
  /** Asks for a frame, so opening or closing the field repaints. */
  schedule: (layers: PaintLayers) => void;
  /** Paints a stretch of the open cell's text. */
  onTextColor?: (at: CharRange, color: string | null) => void;
  /** Paints the whole cell when no stretch is singled out. */
  onFormatColor?: (color: string | null) => void;
  /** Where the ribbon's colour button finds the field's selection. */
  textColorVia?: { current: ((color: string | null) => void) | null };
}

/**
 * Reading a cell's text: the read-only field over it, the stretch of it the
 * reader selects to colour, and the list a validation rule offers.
 *
 * The field is DOM over the canvas so its text can be selected and copied; it
 * is read-only by construction — every edit the browser can make is refused,
 * and a second lock puts back anything that slipped through. The list is a
 * viewer's list too: choosing a value closes it rather than writing anything
 * back to the file.
 */
export function useGridEditing({
  path,
  sheet,
  selection,
  layout,
  lookups: { cellAt, mergeAt },
  metrics: { displayOfRow, cols, rows, headerW, headerH },
  freeze,
  viewport: { viewportRef, zoomRef },
  schedule,
  onTextColor,
  onFormatColor,
  textColorVia,
}: UseGridEditingOptions) {
  const [editing, setEditing] = useState<CellPos | null>(null);
  const editingRef = useRef(editing);
  editingRef.current = editing;
  const editorRef = useRef<HTMLDivElement>(null);

  const [valueList, setValueList] = useState<{
    x: number;
    y: number;
    items: string[];
  } | null>(null);
  const valueListTrigger = useRef<"pointer" | "keyboard">("pointer");
  const valueListRef = useRef<HTMLDivElement>(null);
  /** The element the keys came from, to get them back when the box closes. */
  const valueListReturn = useRef<HTMLElement | null>(null);

  /**
   * Opens the text of a cell over it, which is what a double-click and F2 both
   * come to. A merged cell opens as its top-left corner, since that is the only
   * part of the merge the text is in — the rest of it reads as empty — and an
   * empty cell has nothing to offer, so it stays a plain press.
   */
  const openEditor = useCallback(
    (row: number, col: number) => {
      const merge = mergeAt(row, col);
      const at = { row: merge?.row ?? row, col: merge?.col ?? col };
      if ((cellAt(at.row, at.col)?.text ?? "") === "") return;
      setEditing(at);
    },
    [mergeAt, cellAt],
  );

  /**
   * F2 opens the active cell's text, which is the keyboard's way to what a
   * double-click on it does — and the one that works without the pointer.
   *
   * On `window` for the reason Ctrl+A is: a press that landed on a toolbar
   * button leaves the focus there, and the key still has to reach the sheet.
   * What is focused elsewhere keeps it: a field is typing into its own text, and
   * the sheet strip is not the sheet — Excel's F2 means nothing over a tab, so
   * neither does this one.
   */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "F2" || event.ctrlKey || event.metaKey || event.altKey) return;
      const target = event.target as HTMLElement | null;
      if (target?.closest("input, textarea, [contenteditable], [data-sheet-strip]")) return;
      const at = selectionAnchor(selection);
      openEditor(at.row, at.col);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [selection, openEditor]);

  /**
   * The field over a cell is moved by the paint pass rather than by React — a
   * scroll re-renders nothing — so opening or closing one has to ask for a frame
   * the way a scroll does.
   */
  useEffect(() => {
    schedule("both");
  }, [editing, schedule]);

  /** It belongs to a cell on a sheet, and goes when that sheet does. */
  useEffect(() => {
    setEditing(null);
  }, [path, sheet]);

  /**
   * Focused as it opens, with the caret at the end of the text.
   *
   * A frame later: the field mounts hidden and the paint pass shows it, and an
   * element with `display: none` cannot take the focus. Focusing straight away
   * left the keys on the sheet, so Escape did not close the field until it had
   * been clicked into. The paint pass was scheduled by the effect just above,
   * so its frame runs before this one.
   */
  useEffect(() => {
    const el = editorRef.current;
    if (!editing || !el) return;
    const view = viewportRef.current;
    const frame = requestAnimationFrame(() => {
      el.focus({ preventScroll: true });
      const range = document.createRange();
      range.selectNodeContents(el);
      range.collapse(false);
      const selection = window.getSelection();
      selection?.removeAllRanges();
      selection?.addRange(range);
    });
    return () => {
      cancelAnimationFrame(frame);
      // Hand the keys back to the sheet when the field goes, unless the press
      // that closed it already gave them to something else.
      const active = document.activeElement;
      if (!active || active === document.body || el.contains(active)) {
        view?.focus({ preventScroll: true });
      }
    };
  }, [editing, viewportRef]);

  /**
   * Nothing may change the text. A native listener, because this is the one
   * event that can still be cancelled while the change is only proposed —
   * every edit the browser knows how to make arrives as one of these, whatever
   * it was typed, pasted, dropped or dragged in.
   */
  useEffect(() => {
    const el = editorRef.current;
    if (!editing || !el) return;
    const refuse = (event: Event) => event.preventDefault();
    el.addEventListener("beforeinput", refuse);
    return () => el.removeEventListener("beforeinput", refuse);
  }, [editing]);

  /**
   * And a second lock behind that one, because the first is not the only way in:
   * `execCommand` — which is what a context menu's Paste uses — makes its edit
   * without proposing one first, so there is nothing there to refuse. Whatever
   * arrives by any route is put straight back.
   */
  useEffect(() => {
    const el = editorRef.current;
    if (!editing || !el) return;
    /**
     * The value as it was read, compared on the text alone: the field's colours
     * are the reader's to change — that is what its selection is for — so a
     * check on the whole `innerHTML` would undo a colour the moment it was laid
     * down, which is exactly what it did before this was text-only.
     */
    const want = el.textContent ?? "";
    const observer = new MutationObserver(() => {
      if (el.textContent === want) return;
      el.textContent = want;
    });
    observer.observe(el, { childList: true, characterData: true, subtree: true });
    return () => observer.disconnect();
  }, [editing]);

  /**
   * The characters of the open value the reader has selected, if any.
   *
   * The field is read-only, so this is the one thing it can still be used for
   * besides copying: a stretch of the value singled out to be coloured. It is
   * reported up as offsets rather than as anything DOM-shaped, because the cell
   * behind it belongs to the grid and not to the field.
   */
  const selectedText = useCallback((): {
    row: number;
    col: number;
    from: number;
    to: number;
  } | null => {
    const el = editorRef.current;
    const at = editingRef.current;
    if (!el || !at) return null;
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0 || selection.isCollapsed) return null;
    const range = selection.getRangeAt(0);
    if (!el.contains(range.startContainer) || !el.contains(range.endContainer)) return null;
    // Offsets within the field's own text, counted by walking its nodes: the
    // field draws the runs as spans, and a range across two of them has to
    // come out as one stretch however many spans it crossed.
    const offsetIn = (node: Node, offset: number): number => {
      let total = 0;
      const walk = (current: Node): boolean => {
        if (current === node) {
          total += offset;
          return true;
        }
        if (current.nodeType === Node.TEXT_NODE) {
          total += (current as Text).length;
          return false;
        }
        for (const child of Array.from(current.childNodes)) {
          if (walk(child)) return true;
        }
        return false;
      };
      walk(el);
      return total;
    };
    const a = offsetIn(range.startContainer, range.startOffset);
    const b = offsetIn(range.endContainer, range.endOffset);
    return { row: at.row, col: at.col, from: Math.min(a, b), to: Math.max(a, b) };
  }, []);

  /**
   * The stretch the reader last had selected inside the field.
   *
   * Pressing the ribbon's button takes the focus and closes the field, so by
   * the time the click arrives the selection is gone. It is kept here as it is
   * made and survives that close — the close is exactly what the colour is
   * about to act on. It goes when another cell is opened.
   */
  const keptStretch = useRef<CharRange | null>(null);

  /** Where the caret belongs once the field has been redrawn, or null. */
  const caretAfter = useRef<number | null>(null);

  const colorText = useCallback(
    (color: string | null) => {
      // The live selection first; failing that, the stretch kept from the field
      // that a press has just closed — and only while that field is still the
      // one being coloured. A stretch belongs to the cell it was taken in: once
      // the reader has moved on to another cell, keeping it would paint the
      // colour onto the sheet behind them and leave the cell they are looking
      // at untouched, which reads as the button doing nothing at all.
      const stretch = selectedText() ?? (editing ? keptStretch.current : null);
      if (stretch) {
        onTextColor?.(stretch, color);
        keptStretch.current = stretch;
        // The press takes the browser's selection and the repaint rebuilds the
        // field's nodes, which would otherwise leave the caret at the very
        // start. Putting it at the end of what was just coloured reads as "that
        // is done" — and the selection is not needed again, since the button
        // keeps the stretch for as long as the field is open.
        caretAfter.current = stretch.to;
      } else {
        onFormatColor?.(color);
      }
    },
    [selectedText, onTextColor, onFormatColor, editing],
  );

  /**
   * Puts the caret back after the repaint that follows a colour: at the end of
   * the stretch that was painted. A refresh that dropped the caret to the start
   * of the value read as the field having reset under the reader.
   */
  useEffect(() => {
    const asked = caretAfter.current;
    const el = editorRef.current;
    if (asked === null || !el || !editing) return;
    caretAfter.current = null;
    // After the browser has laid the new nodes out, or the range is built over
    // spans that are about to be replaced.
    const frame = requestAnimationFrame(() => {
      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      const ends: { node: Text; start: number }[] = [];
      let total = 0;
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const text = node as Text;
        ends.push({ node: text, start: total });
        total += text.length;
      }
      for (let i = ends.length - 1; i >= 0; i -= 1) {
        if (ends[i].start > asked) continue;
        const range = document.createRange();
        range.setStart(ends[i].node, Math.min(asked - ends[i].start, ends[i].node.length));
        range.collapse(true);
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(range);
        return;
      }
    });
    return () => cancelAnimationFrame(frame);
  });

  /**
   * The same function, handed up so the ribbon's button can reach the field's
   * selection. Registered once and forwarding through a ref: `colorText` gets
   * a new identity whenever the field opens or closes — which is exactly when
   * the button is pressed — and tearing the registration down at that moment
   * left the press with nothing to call.
   */
  const colorTextRef = useRef<((color: string | null) => void) | null>(null);
  colorTextRef.current = colorText;
  useEffect(() => {
    if (!textColorVia) return;
    textColorVia.current = (color) => colorTextRef.current?.(color);
    return () => {
      textColorVia.current = null;
    };
  }, [textColorVia]);

  /**
   * Keeps the field's selection as it is made, so the button can still ask for
   * it after the press has closed the field.
   */
  useEffect(() => {
    const el = editorRef.current;
    if (!editing || !el) return;
    // A cell opened: whatever the last one had singled out is a different
    // cell's text, so it is not this field's to colour.
    keptStretch.current = null;
    const keep = () => {
      const stretch = selectedText();
      // Only ever replaced by a real stretch. Every press clears the document
      // selection and fires this with nothing, and taking that as the answer
      // would throw away the stretch the press is about to act on.
      if (stretch) keptStretch.current = stretch;
    };
    document.addEventListener("selectionchange", keep);
    window.addEventListener("pointerup", keep, true);
    window.addEventListener("keyup", keep, true);
    return () => {
      document.removeEventListener("selectionchange", keep);
      window.removeEventListener("pointerup", keep, true);
      window.removeEventListener("keyup", keep, true);
    };
  }, [editing, selectedText]);

  /**
   * A press puts the field away, the way leaving a cell does in Excel — but
   * only a press on the sheet. The ribbon's buttons are a press elsewhere that
   * is doing something to this cell rather than to another one: closing the
   * field on the way would take its selection with it, which is the very thing
   * the font-colour button is about to act on.
   */
  useEffect(() => {
    if (!editing) return;
    const onDown = (event: PointerEvent) => {
      if (editorRef.current?.contains(event.target as Node)) return;
      const onRibbon = (event.target as HTMLElement | null)?.closest("[data-ribbon]");
      if (onRibbon) {
        // The press is already taking the selection apart, so read it now; the
        // field stays open and the button acts on this stretch.
        const stretch = selectedText();
        if (stretch) keptStretch.current = stretch;
        return;
      }
      const stretch = selectedText();
      if (stretch) keptStretch.current = stretch;
      setEditing(null);
    };
    document.addEventListener("pointerdown", onDown, true);
    return () => document.removeEventListener("pointerdown", onDown, true);
    // The listener is only wanted while a cell is open — `selectedText` reads
    // the selection as it stands at the moment of the press, which is what
    // should be kept, not the one the effect closed over when it mounted.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editing]);

  /** The validation rule over a sheet cell, independent of the paint view. */
  const validationAtCell = useCallback(
    (row: number, col: number) => {
      for (const rule of layout?.validations ?? []) {
        for (const range of rule.ranges) {
          if (
            row >= range.row &&
            row < range.row + range.rows &&
            col >= range.col &&
            col < range.col + range.cols
          ) {
            return rule;
          }
        }
      }
      return null;
    },
    [layout],
  );

  /** The rule the cursor sits on, when it is one a dropdown can be opened on. */
  const dropdownRuleAt = useCallback(
    (row: number, col: number) => {
      const rule = validationAtCell(row, col);
      return rule && rule.kind === "list" && !rule.hideDropdown ? rule : null;
    },
    [validationAtCell],
  );

  /**
   * Opens the list a validation rule offers under the active cell's arrow, at
   * the cell's bottom-left corner, and marks it active so Alt+Down can reach
   * the same box. The list is a viewer's list: this app does not write a value
   * back, so choosing one closes it rather than inventing an edit the file does
   * not have.
   */
  const openValueList = useCallback(
    (rule: DataValidation, row: number, col: number, trigger: "pointer" | "keyboard") => {
      const el = viewportRef.current;
      if (!el) return;
      const display = displayOfRow(row);
      if (display < 0) return;
      const z = zoomRef.current;
      const rect = el.getBoundingClientRect();
      const sheetX = cols.offsets[col] ?? 0;
      const sheetY = rows.offsets[display] ?? 0;
      const h = spanAt(rows.offsets, display);
      const screenX = (headerW + sheetX) * z - (col < freeze.cols ? 0 : el.scrollLeft);
      const screenY = (headerH + sheetY) * z - (display < freeze.rows ? 0 : el.scrollTop);
      void validationListItems(path, sheet, rule.formula1, layout?.names).then((items) => {
        if (items.length === 0) return;
        const boxHeight = Math.min(items.length * 24 + 8, 272);
        const y = Math.min(rect.top + screenY + h * z + 2, window.innerHeight - boxHeight - 8);
        const x = Math.min(rect.left + screenX, window.innerWidth - 208);
        valueListTrigger.current = trigger;
        // Where the keys came from: the cell, or the field a list-validated
        // cell is being read in — Escape has to give the caret back to it.
        valueListReturn.current =
          trigger === "keyboard" ? (document.activeElement as HTMLElement | null) : null;
        setValueList({ x, y, items });
      });
    },
    [
      path,
      sheet,
      layout?.names,
      displayOfRow,
      cols,
      rows,
      freeze,
      headerW,
      headerH,
      viewportRef,
      zoomRef,
    ],
  );

  /**
   * Whether a press landed on that arrow. The painter puts the button on the
   * cell's right border — it hangs over the next column — and pins it to the
   * bottom of the cell, so the geometry here has to match `paintOverlay`'s
   * exactly or a press that looks like it is on the button falls beside it.
   */
  const handleDropdownPress = useCallback(
    (clientX: number, clientY: number): boolean => {
      const at = activeArea(selection);
      if (at.kind !== "cell") return false;
      const rule = validationAtCell(at.row, at.col);
      if (!rule || rule.kind !== "list" || rule.hideDropdown) return false;
      const el = viewportRef.current;
      if (!el) return false;
      const display = displayOfRow(at.row);
      if (display < 0) return false;

      const z = zoomRef.current;
      const rect = el.getBoundingClientRect();
      const sheetX = cols.offsets[at.col] ?? 0;
      const sheetY = rows.offsets[display] ?? 0;
      const w = spanAt(cols.offsets, at.col);
      const h = spanAt(rows.offsets, display);
      if (w <= 0 || h <= 0) return false;
      const screenX = (headerW + sheetX) * z - (at.col < freeze.cols ? 0 : el.scrollLeft);
      const screenY = (headerH + sheetY) * z - (display < freeze.rows ? 0 : el.scrollTop);
      const size = Math.min(16, Math.max(9, h - 2)) * z;
      const left = rect.left + screenX + (w - 1) * z;
      const top = rect.top + screenY + (h - size / z - 2) * z;
      if (clientX < left || clientX > left + size || clientY < top || clientY > top + size) {
        return false;
      }
      valueListTrigger.current = "pointer";
      openValueList(rule, at.row, at.col, "pointer");
      return true;
    },
    [
      selection,
      validationAtCell,
      displayOfRow,
      cols,
      rows,
      freeze,
      headerW,
      headerH,
      viewportRef,
      zoomRef,
      openValueList,
    ],
  );

  /**
   * Alt+Down, Excel's way to a list-validated cell's choices from the keyboard.
   *
   * It has to work from two places: over the sheet, on the cursor's cell, and
   * from inside the open field, since that is where the caret is once the cell
   * is being read — a field swallows its own keys, so this cannot be a branch
   * of the sheet's key handler. Like F2 it lives on `window` so a press that
   * left the focus on a toolbar button does not take the shortcut away.
   */
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "ArrowDown" || !event.altKey || event.ctrlKey || event.metaKey) return;
      // Over the sheet the key handler already answered it; this is for the
      // caret being in a field, where that handler never sees the press.
      if (event.defaultPrevented) return;
      const target = event.target;
      if (target instanceof Element && target.closest("[data-sheet-strip]")) return;
      const at = editing ?? selectionAnchor(selection);
      const rule = dropdownRuleAt(at.row, at.col);
      if (!rule) return;
      event.preventDefault();
      // A box already up is the keyboard's from here, whatever opened it.
      valueListTrigger.current = "keyboard";
      valueListReturn.current = document.activeElement as HTMLElement | null;
      valueListRef.current?.focus({ preventScroll: true });
      if (!valueList) openValueList(rule, at.row, at.col, "keyboard");
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [selection, editing, dropdownRuleAt, openValueList, valueList]);

  // A list belongs to a cell on screen; a scroll or a press anywhere else is
  // the end of it. Escape closes it, as it closes every menu. Opened from Alt+Down
  // it takes the keys instead of the cell: the arrows walk the choices and
  // Enter, in a viewer, only puts the box away.
  useEffect(() => {
    if (!valueList) return;
    const close = () => setValueList(null);
    const view = viewportRef.current;
    if (valueListTrigger.current === "keyboard") {
      valueListRef.current?.focus({ preventScroll: true });
    }
    /** Who has the keys now: the sheet, or the field the list was opened from. */
    const giveBack = () => {
      valueListReturn.current?.focus({ preventScroll: true });
      valueListReturn.current = null;
    };
    const key = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        close();
        if (valueListTrigger.current === "keyboard") giveBack();
        return;
      }
      // A press that opened the box is a press on the sheet, and the sheet's
      // own key handling is what the arrows mean there.
      if (valueListTrigger.current !== "keyboard") return;
      const box = valueListRef.current;
      if (!box) return;
      const options = Array.from(box.querySelectorAll<HTMLElement>('[role="option"]'));
      if (options.length === 0) return;
      const current = options.findIndex((one) => one.dataset.active === "true");
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        const next =
          event.key === "ArrowDown"
            ? Math.min(options.length - 1, current + 1)
            : Math.max(0, current < 0 ? options.length - 1 : current - 1);
        options.forEach((one, index) => {
          if (index === next) one.dataset.active = "true";
          else delete one.dataset.active;
        });
        options[next].scrollIntoView({ block: "nearest" });
        return;
      }
      if (event.key === "Enter" || event.key === "Tab") {
        // Nothing here writes a value back, so taking a choice closes the box.
        event.preventDefault();
        close();
        giveBack();
      }
    };
    window.addEventListener("pointerdown", close, true);
    window.addEventListener("keydown", key);
    view?.addEventListener("scroll", close);
    return () => {
      window.removeEventListener("pointerdown", close, true);
      window.removeEventListener("keydown", key);
      view?.removeEventListener("scroll", close);
    };
  }, [valueList, viewportRef]);

  return {
    editing,
    editingRef,
    editorRef,
    closeEditor: () => setEditing(null),
    openEditor,
    valueList,
    valueListRef,
    valueListTrigger,
    valueListReturn,
    closeValueList: () => setValueList(null),
    openValueList,
    handleDropdownPress,
    dropdownRuleAt,
  };
}
