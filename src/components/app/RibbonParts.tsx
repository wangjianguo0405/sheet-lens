import { useEffect, useState, type ReactNode } from "react";
import { ChevronDown, PaintBucket } from "lucide-react";
import { useTranslation } from "react-i18next";

import { Button } from "@/components/ui/button";
import { ColorPalette } from "@/components/shared/ColorPalette";
import { Hint } from "@/components/shared/Hint";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuRadioGroup,
  DropdownMenuRadioItem,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { cn } from "@/lib/ui/utils";

/**
 * The faces to offer when the machine cannot be asked — a build without the
 * backend command, or a page running outside Tauri. The list is the fonts the
 * documents this viewer is built for are actually set in, plus the Latin faces
 * Excel itself starts from.
 */
export const FONT_FAMILIES = [
  "Calibri",
  "Arial",
  "Times New Roman",
  "游ゴシック",
  "Yu Gothic",
  "ＭＳ Ｐゴシック",
  "ＭＳ ゴシック",
  "Meiryo",
  "等线",
  "宋体",
  "微软雅黑",
];

/**
 * One labelled block of the ribbon. The label sits under its controls the way
 * Excel's group names do, and a rule between groups is what tells one from the
 * next — without it a row of small icons reads as one undifferentiated strip.
 */
export function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="flex shrink-0 flex-col justify-between gap-1 border-l border-border px-2 first:border-l-0 first:pl-0">
      <div className="flex items-center gap-0.5">{children}</div>
      <span className="text-center text-[9px] leading-none tracking-wide text-muted-foreground/80 uppercase">
        {label}
      </span>
    </div>
  );
}

/** A ribbon button that reads as pressed, for the toggles among them. */
export function Toggle({
  pressed,
  onClick,
  title,
  children,
}: {
  pressed: boolean;
  onClick: () => void;
  title: string;
  children: ReactNode;
}) {
  return (
    <Hint label={title}>
      <Button
        size="sm"
        variant={pressed ? "secondary" : "ghost"}
        className="h-6 min-w-6 gap-1 px-1 text-[11px]"
        onClick={onClick}
        aria-pressed={pressed}
        aria-label={title}
      >
        {children}
      </Button>
    </Hint>
  );
}

/**
 * The font size box. It keeps a draft of what is being typed so the cell's own
 * size does not overwrite a half-typed number; the choice lands on Enter or on
 * leaving the box, and the box then takes the size in force again.
 */
export function SizeBox({ sizePx, onPick }: { sizePx: number; onPick: (sizePx: number) => void }) {
  const points = Math.round(((sizePx * 3) / 4) * 10) / 10;
  const [draft, setDraft] = useState(String(points));
  useEffect(() => setDraft(String(points)), [points]);

  const commit = () => {
    const asked = Number(draft.replace(",", "."));
    if (Number.isFinite(asked) && asked > 0) onPick((asked * 4) / 3);
    else setDraft(String(points));
  };

  return (
    <input
      type="text"
      inputMode="decimal"
      value={draft}
      onChange={(event) => setDraft(event.target.value)}
      onBlur={commit}
      onKeyDown={(event) => {
        if (event.key === "Enter") {
          event.preventDefault();
          commit();
          (event.target as HTMLInputElement).blur();
        }
      }}
      className="h-6 w-11 rounded-sm border border-input bg-transparent px-1 text-[11px] tabular-nums outline-none focus-visible:border-ring"
    />
  );
}

/**
 * The face picker, shared by the ribbon and the mini toolbar. The toolbar asks
 * for the narrow form, which is all a floating strip has room for.
 */
export function FontFamilySelect({
  family,
  fonts,
  onPick,
  compact = false,
}: {
  family: string | null;
  fonts: string[];
  onPick: (family: string) => void;
  compact?: boolean;
}) {
  const { t } = useTranslation();
  return (
    <DropdownMenu>
      <Hint label={t("ribbon.fontFamily")}>
        <DropdownMenuTrigger asChild>
          <Button
            size="sm"
            variant="ghost"
            className={cn(
              "h-6 justify-between gap-1 px-1.5 text-[11px] font-normal",
              compact ? "max-w-24" : "max-w-32",
            )}
          >
            <span className="truncate">{family ?? t("ribbon.defaultFont")}</span>
            <ChevronDown className="size-3 shrink-0 opacity-60" />
          </Button>
        </DropdownMenuTrigger>
      </Hint>
      <DropdownMenuContent align="start" className="max-h-80 min-w-44 overflow-y-auto">
        <DropdownMenuRadioGroup value={family ?? ""} onValueChange={(value) => onPick(value)}>
          {fonts.map((name) => (
            <DropdownMenuRadioItem
              key={name}
              value={name}
              className="text-xs"
              style={{ fontFamily: name }}
            >
              {name}
            </DropdownMenuRadioItem>
          ))}
        </DropdownMenuRadioGroup>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

/** The review fill, as Excel's paint bucket and its caret. */
export function FillColorSplit({
  color,
  onPick,
}: {
  color: string;
  onPick: (fill: string | null) => void;
}) {
  const { t } = useTranslation();
  return (
    <div className="flex items-stretch">
      <Hint label={t("toolbar.fill")}>
        <Button
          size="sm"
          variant="ghost"
          className="h-6 rounded-r-none px-1.5"
          onClick={() => onPick(color)}
        >
          <span className="flex flex-col items-center justify-center">
            <PaintBucket className="size-3.5" />
            <span
              aria-hidden
              className="mt-px h-[3px] w-4 rounded-[1px] ring-1 ring-foreground/20 ring-inset"
              style={{ background: color }}
            />
          </span>
        </Button>
      </Hint>
      <DropdownMenu>
        <Hint label={t("toolbar.fill")}>
          <DropdownMenuTrigger asChild>
            <Button size="sm" variant="ghost" className="h-6 rounded-l-none px-0.5">
              <ChevronDown className="size-3" />
            </Button>
          </DropdownMenuTrigger>
        </Hint>
        <DropdownMenuContent align="start" className="min-w-[13.5rem]">
          <ColorPalette variant="dropdown" current={color} onPick={onPick} />
        </DropdownMenuContent>
      </DropdownMenu>
    </div>
  );
}

/** The font colour, the A and the caret beside it. */
export function FontColorSplit({
  color,
  onPick,
}: {
  color: string;
  onPick: (color: string | null) => void;
}) {
  const { t } = useTranslation();
  return (
    <div className="flex items-stretch">
      <Hint label={t("ribbon.fontColor")}>
        <Button
          size="sm"
          variant="ghost"
          className="h-6 rounded-r-none px-1.5"
          // On the press rather than the click: the press is what would take the
          // focus, and with it the field's selection. Painting on it leaves the
          // field open and the stretch still selected.
          onPointerDown={(event) => {
            event.preventDefault();
            onPick(color);
          }}
          aria-label={t("ribbon.fontColor")}
        >
          <span className="flex flex-col items-center justify-center">
            <span className="text-[11px] leading-none font-semibold">A</span>
            <span
              aria-hidden
              className="mt-px h-[3px] w-4 rounded-[1px] ring-1 ring-foreground/20 ring-inset"
              style={{ background: color }}
            />
          </span>
        </Button>
      </Hint>
      <DropdownMenu>
        <Hint label={t("ribbon.fontColor")}>
          <DropdownMenuTrigger asChild>
            <Button
              size="sm"
              variant="ghost"
              className="h-6 rounded-l-none px-0.5"
              aria-label={t("ribbon.moreFontColors")}
            >
              <ChevronDown className="size-3" />
            </Button>
          </DropdownMenuTrigger>
        </Hint>
        <DropdownMenuContent align="start" className="min-w-[13.5rem]">
          <ColorPalette
            variant="dropdown"
            current={color}
            onPick={onPick}
            clearLabel={t("ribbon.fontColorAuto")}
          />
        </DropdownMenuContent>
      </DropdownMenu>
    </div>
  );
}
