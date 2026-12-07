import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import {
  AlignCenter,
  AlignCenterVertical,
  AlignLeft,
  AlignRight,
  Bold,
  Italic,
  Underline,
  WrapText,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import type { ActiveCellStyle, CellFormat } from "@/lib/model/formats";
import type { Point } from "@/lib/core/geometry";
import {
  FillColorSplit,
  FontColorSplit,
  FontFamilySelect,
  SizeBox,
  Toggle,
} from "@/components/app/RibbonParts";

export interface MiniToolbarProps {
  at: Point;
  activeStyle: ActiveCellStyle | null;
  fonts: string[];
  onFormat: (patch: CellFormat | null) => void;
  markColor: string;
  onMark: (fill: string | null) => void;
  fontColor: string;
  onFontColor: (color: string | null) => void;
  onClose: () => void;
}

/**
 * Excel's mini toolbar: the formatting controls that follow a cell's
 * right-click, floating above the context menu. It holds what this viewer has
 * — the face, the size, the three switches, the two colours and the
 * alignments — rather than Excel's full set, and every button is the ribbon's
 * own control.
 */
export function MiniToolbar({
  at,
  activeStyle,
  fonts,
  onFormat,
  markColor,
  onMark,
  fontColor,
  onFontColor,
  onClose,
}: MiniToolbarProps) {
  const { t } = useTranslation();
  const style = activeStyle?.style ?? null;
  const family = activeStyle?.family ?? null;
  const sizePx = activeStyle?.sizePx ?? 12;
  const horizontal = style?.horizontal ?? null;
  const vertical = style?.vertical ?? "bottom";

  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null);
  /**
   * Excel puts the strip above the context menu when there is room and below it
   * when there is not, aligned with the menu's left edge. The menu is a Radix
   * portal that has finished positioning by the next frame, so the measurement
   * waits one; the strip stays hidden until it has an answer.
   */
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    setPos(null);
    // The menu runs a 100ms zoom/fade on open; measuring during it would align
    // to the animated rect and leave the strip a few pixels off. It stays
    // hidden until the animation has settled.
    const timer = window.setTimeout(() => {
      const margin = 8;
      const menus = document.querySelectorAll<HTMLElement>("[data-cell-menu]");
      const rect = menus[menus.length - 1]?.getBoundingClientRect();
      const sheet = document
        .querySelector<HTMLElement>("[data-sheet-viewport]")
        ?.getBoundingClientRect();
      const width = el.offsetWidth;
      const height = el.offsetHeight;
      // The near edge: a menu that opened left of the pointer (the cell is near
      // the right edge) makes the strip right-align to the menu, otherwise the
      // left edges meet. The menu is anchored at the cell, so this is also the
      // cell's near edge.
      const alignRight = rect ? (rect.left + rect.right) / 2 < at.x : at.x > window.innerWidth / 2;
      let left = rect
        ? alignRight
          ? rect.right - width
          : rect.left
        : alignRight
          ? at.x - width
          : at.x;
      left = Math.max(margin, Math.min(left, window.innerWidth - width - margin));
      // Above the menu while that stays inside the sheet. A click on the top
      // rows would otherwise put the strip over the ribbon, and Excel puts it
      // below the menu there.
      const sheetTop = sheet?.top ?? margin;
      let top = (rect ? rect.top : at.y) - height - 4;
      if (top < sheetTop + 4) top = (rect ? rect.bottom : at.y) + 4;
      top = Math.max(margin, Math.min(top, window.innerHeight - height - margin));
      setPos({ left, top });
    }, 140);
    return () => window.clearTimeout(timer);
  }, [at]);

  // The toolbar is its own layer, so it has to dismiss itself: a press outside
  // it and its own dropdowns, a scroll (the selection moves under it), Escape,
  // or a window resize. A press inside a Radix popper is a palette or a menu
  // belonging to one of its buttons, not a dismissal.
  useEffect(() => {
    const onDown = (event: PointerEvent) => {
      const target = event.target as HTMLElement | null;
      if (target?.closest("[data-mini-toolbar]")) return;
      if (target?.closest("[data-radix-popper-content-wrapper]")) return;
      onClose();
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    // Only the sheet's own scroll dismisses it. Listening on the window caught
    // the scroll a dropdown does to bring its palette on screen, which closed
    // the strip the moment a colour was opened.
    const viewport = document.querySelector<HTMLElement>("[data-sheet-viewport]");
    const onScroll = () => onClose();
    document.addEventListener("pointerdown", onDown, true);
    window.addEventListener("keydown", onKey);
    viewport?.addEventListener("scroll", onScroll);
    window.addEventListener("resize", onClose);
    return () => {
      document.removeEventListener("pointerdown", onDown, true);
      window.removeEventListener("keydown", onKey);
      viewport?.removeEventListener("scroll", onScroll);
      window.removeEventListener("resize", onClose);
    };
  }, [onClose]);

  return createPortal(
    <div
      ref={ref}
      data-mini-toolbar
      style={{
        left: pos?.left ?? 0,
        top: pos?.top ?? 0,
        visibility: pos ? "visible" : "hidden",
      }}
      className="pointer-events-auto fixed z-50 flex flex-col gap-1 rounded-md border border-border bg-popover p-1 text-popover-foreground shadow-lg"
    >
      <div className="flex items-center gap-0.5">
        <FontFamilySelect
          family={family}
          fonts={fonts}
          onPick={(value) => onFormat({ family: value })}
          compact
        />
        <SizeBox sizePx={sizePx} onPick={(value) => onFormat({ sizePx: value })} />
        <Toggle
          pressed={horizontal === "left"}
          onClick={() => onFormat({ horizontal: "left" })}
          title={t("ribbon.alignLeft")}
        >
          <AlignLeft className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={horizontal === "center"}
          onClick={() => onFormat({ horizontal: "center" })}
          title={t("ribbon.alignCenter")}
        >
          <AlignCenter className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={horizontal === "right"}
          onClick={() => onFormat({ horizontal: "right" })}
          title={t("ribbon.alignRight")}
        >
          <AlignRight className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={vertical === "middle"}
          onClick={() => onFormat({ vertical: vertical === "middle" ? "bottom" : "middle" })}
          title={t("ribbon.alignMiddle")}
        >
          <AlignCenterVertical className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={style?.wrap ?? false}
          onClick={() => onFormat({ wrap: !(style?.wrap ?? false) })}
          title={t("ribbon.wrap")}
        >
          <WrapText className="size-3.5" />
        </Toggle>
      </div>
      <div className="flex items-center gap-0.5">
        <Toggle
          pressed={style?.bold ?? false}
          onClick={() => onFormat({ bold: !(style?.bold ?? false) })}
          title={t("ribbon.bold")}
        >
          <Bold className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={style?.italic ?? false}
          onClick={() => onFormat({ italic: !(style?.italic ?? false) })}
          title={t("ribbon.italic")}
        >
          <Italic className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={style?.underline === "single" || style?.underline === "double"}
          onClick={() => onFormat({ underline: style?.underline ? null : "single" })}
          title={t("ribbon.underline")}
        >
          <Underline className="size-3.5" />
        </Toggle>
        <FillColorSplit color={markColor} onPick={onMark} />
        <FontColorSplit color={fontColor} onPick={onFontColor} />
      </div>
    </div>,
    document.body,
  );
}
