import type { RefObject } from "react";

import type { RichRun } from "@/lib/data/excel";

export interface CellEditorProps {
  editorRef: RefObject<HTMLDivElement | null>;
  /** The workbook's runs for the cell, when it carries rich text. */
  runs: RichRun[] | null;
  text: string;
  /** What a run with a font but no colour of its own draws in. */
  defaultInk: string;
  onClose: () => void;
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
export function CellEditor({ editorRef, runs, text, defaultInk, onClose }: CellEditorProps) {
  return (
    <div
      ref={editorRef}
      contentEditable
      suppressContentEditableWarning
      spellCheck={false}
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
