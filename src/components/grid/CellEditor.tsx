import { useEffect, useRef, type PointerEvent as ReactPointerEvent, type RefObject } from "react";

import type { CellPos, RichCell, RichRun } from "@/lib/data/excel";
import { formatKey, textRuns, type TextColors } from "@/lib/model/formats";
import { canvasTheme } from "@/lib/render/canvasTheme";

export interface CellEditorProps {
  editorRef: RefObject<HTMLDivElement | null>;
  /** The cell the field sits on, which its text and runs are read for. */
  at: CellPos;
  text: string;
  /** The workbook's rich-text cells, whose runs this cell may carry. */
  richCells?: RichCell[];
  /** The reader's hand-coloured stretches, laid over the file's runs. */
  textColors?: TextColors;
  sheet: string;
  onClose: () => void;
}

interface Caret {
  node: Node;
  offset: number;
}

interface DragHold {
  cleanup: () => void;
}

/** The field's text in order, and where each text node starts in it. */
function flatText(el: HTMLElement): { text: string; parts: { node: Text; start: number }[] } {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  const parts: { node: Text; start: number }[] = [];
  let text = "";
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const part = node as Text;
    parts.push({ node: part, start: text.length });
    text += part.data;
  }
  return { text, parts };
}

/** The caret at a flat offset of the field's text, or null when it is empty. */
function caretAtFlat(parts: { node: Text; start: number }[], index: number): Caret | null {
  for (let i = parts.length - 1; i >= 0; i -= 1) {
    const part = parts[i];
    if (index >= part.start) {
      return { node: part.node, offset: Math.min(index - part.start, part.node.length) };
    }
  }
  return parts.length > 0 ? { node: parts[0].node, offset: 0 } : null;
}

/** The word around a flat offset, for a double click. */
function wordAround(text: string, index: number): { start: number; end: number } | null {
  let found: { start: number; end: number; word: boolean } | null = null;
  for (const seg of new Intl.Segmenter(undefined, { granularity: "word" }).segment(text)) {
    const end = seg.index + seg.segment.length;
    if (index < seg.index || index > end) continue;
    if (seg.isWordLike) return { start: seg.index, end };
    found ??= { start: seg.index, end, word: false };
  }
  return found;
}

/**
 * The cell's text, lifted out of the painting so it can be selected and
 * copied with the mouse, which painted text cannot be. It is a field only in
 * looks: every way of changing it is refused below, so what is read is what
 * the workbook holds. Escape, Enter and a press anywhere else put it back.
 *
 * The paint pass positions it — a scroll re-renders nothing — so it starts
 * hidden and is shown once its cell's place is known.
 */
export function CellEditor({
  editorRef,
  at,
  text,
  richCells,
  textColors,
  sheet,
  onClose,
}: CellEditorProps) {
  const hold = useRef<DragHold | null>(null);
  /** The last press, for the click count a pointer event does not carry. */
  const clicks = useRef({ at: -Infinity, x: 0, y: 0, count: 0 });
  useEffect(() => () => hold.current?.cleanup(), []);

  /**
   * What a run with an `<rPr>` but no colour of its own draws in, matching the
   * painter: the cell's colour is not inherited there (see `paintText`).
   */
  const defaultInk = canvasTheme().foreground;
  const file = richCells?.find((cell) => cell.row === at.row && cell.col === at.col)?.runs ?? null;
  /**
   * The reader's own colours are laid over the file's, the same merge the
   * painter reads — otherwise the field draws the file's runs alone and a
   * stretch that was coloured on the sheet goes black the moment the cell is
   * opened.
   */
  const own = textColors?.get(formatKey(sheet, at.row, at.col));
  const runs: RichRun[] | null = own ? textRuns(file, own, text) : file;

  /**
   * Selection is drawn here rather than left to the browser. The field is
   * only as tall as its cell — often a single line — and the browser's own
   * drag rewrites the selection to the end of the text the moment the pointer
   * leaves the box, so moving the mouse up or down out of a one-line cell made
   * the selection jump to the end and back on every move. Instead the press is
   * claimed, the caret under the pointer is found with the pointer clamped to
   * the box, and the selection only ever runs from the press to that caret:
   * dragging past the cell stops at its visible edge, and the field keeps the
   * scroll it had (so the text never scrolls out from under the drag).
   */
  const holdSelection = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;
    const el = event.currentTarget;
    const box = el.getBoundingClientRect();
    // A press on the field's own scrollbars is the browser's to drag.
    if (event.clientX - box.left >= el.clientWidth || event.clientY - box.top >= el.clientHeight) {
      return;
    }

    const prev = clicks.current;
    const repeated =
      event.timeStamp - prev.at < 500 &&
      Math.abs(event.clientX - prev.x) <= 4 &&
      Math.abs(event.clientY - prev.y) <= 4;
    const count = repeated ? prev.count + 1 : 1;
    clicks.current = { at: event.timeStamp, x: event.clientX, y: event.clientY, count };

    const selection = window.getSelection();
    const caretFrom = (clientX: number, clientY: number): Caret | null => {
      const rect = el.getBoundingClientRect();
      const x = Math.min(Math.max(clientX, rect.left + 1), rect.right - 1);
      const y = Math.min(Math.max(clientY, rect.top + 1), rect.bottom - 1);
      const range = document.caretRangeFromPoint(x, y);
      if (!range || !el.contains(range.startContainer)) return null;
      return { node: range.startContainer, offset: range.startOffset };
    };

    // Claim the press: no native caret placement or drag-selection, and no
    // HTML5 drag of the text either.
    event.preventDefault();
    el.focus({ preventScroll: true });
    try {
      el.setPointerCapture(event.pointerId);
    } catch {
      // A synthetic pointer has no active id to capture.
    }

    const first = caretFrom(event.clientX, event.clientY);
    if (!selection || !first) return;
    const { text: content, parts } = flatText(el);
    const flatIndex = (caret: Caret): number => {
      for (let i = parts.length - 1; i >= 0; i -= 1) {
        if (parts[i].node === caret.node) return parts[i].start + caret.offset;
      }
      return 0;
    };

    let anchor: Caret = first;
    if (count >= 3) {
      const start = caretAtFlat(parts, 0) ?? first;
      const end = caretAtFlat(parts, content.length) ?? first;
      selection.setBaseAndExtent(start.node, start.offset, end.node, end.offset);
      anchor = start;
    } else if (count === 2) {
      const word = wordAround(content, flatIndex(first));
      if (word) {
        const start = caretAtFlat(parts, word.start) ?? first;
        const end = caretAtFlat(parts, word.end) ?? first;
        selection.setBaseAndExtent(start.node, start.offset, end.node, end.offset);
        anchor = start;
      } else {
        selection.setBaseAndExtent(first.node, first.offset, first.node, first.offset);
      }
    } else {
      selection.setBaseAndExtent(first.node, first.offset, first.node, first.offset);
    }

    const scrollTop = el.scrollTop;
    const scrollLeft = el.scrollLeft;
    const keepScroll = () => {
      if (el.scrollTop !== scrollTop) el.scrollTop = scrollTop;
      if (el.scrollLeft !== scrollLeft) el.scrollLeft = scrollLeft;
    };

    const state: DragHold = { cleanup: () => {} };
    const onMove = (move: PointerEvent) => {
      keepScroll();
      const caret = caretFrom(move.clientX, move.clientY);
      if (!caret) return;
      selection.setBaseAndExtent(anchor.node, anchor.offset, caret.node, caret.offset);
    };

    const end = () => {
      state.cleanup();
      if (hold.current === state) hold.current = null;
    };

    el.addEventListener("scroll", keepScroll);
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", end, { once: true });
    window.addEventListener("pointercancel", end, { once: true });
    window.addEventListener("blur", end, { once: true });
    state.cleanup = () => {
      el.removeEventListener("scroll", keepScroll);
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", end);
      window.removeEventListener("pointercancel", end);
      window.removeEventListener("blur", end);
    };
    hold.current?.cleanup();
    hold.current = state;
  };

  return (
    <div
      ref={editorRef}
      contentEditable
      suppressContentEditableWarning
      spellCheck={false}
      onPointerDown={holdSelection}
      // Read-only, without `readOnly`: a contenteditable has no such
      // attribute, and its contents have to stay able to carry the
      // per-run colours a plain field could not show at all.
      //
      // The guard is a native `beforeinput` listener (in the grid), not
      // React's `onBeforeInput`: React synthesises that one out of
      // `textInput` and `keypress`, which fire *after* the change has been
      // made, so preventing it changes nothing. Paste and drop are stopped
      // here as well, since they are the two that arrive with their own
      // events.
      onPaste={(event) => event.preventDefault()}
      onDrop={(event) => event.preventDefault()}
      onDragStart={(event) => event.preventDefault()}
      onKeyDown={(event) => {
        if (event.key === "Escape" || event.key === "Enter") {
          event.preventDefault();
          onClose();
          return;
        }
        // A read-only field has nothing for the arrows: not moving the caret
        // keeps Shift+arrow selections intact. Alt+ArrowDown is the exception
        // — it is the sheet's list shortcut, and the window handler that
        // answers it skips anything cancelled here.
        if (event.key.startsWith("Arrow") && !event.altKey) event.preventDefault();
      }}
      // Put in place by the paint pass, which is the thing that knows where the
      // cell is; hidden until it has been, or it would show up at the origin
      // for a frame.
      style={{ display: "none" }}
      className="pointer-events-auto absolute top-0 left-0 overflow-auto break-words whitespace-pre-wrap outline-none select-text"
    >
      {runs ? (
        runs.map((run, index) => (
          <span key={index} style={{ color: run.color ?? (run.font ? defaultInk : undefined) }}>
            {run.text}
          </span>
        ))
      ) : (
        <span>{text}</span>
      )}
    </div>
  );
}
