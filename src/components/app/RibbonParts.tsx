import { useEffect, useState, type ReactNode } from "react";
import { Check, ChevronDown, ChevronsUpDown, PaintBucket } from "lucide-react";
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
 * One block of the ribbon: its controls above, its name under them, the way
 * Excel draws a group. `data-ribbon-group` is what the fit pass counts when it
 * has to take labels away, and what draws the hairline to the next group.
 */
export function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <section
      data-ribbon-group
      aria-label={label}
      className="flex shrink-0 flex-col items-center justify-between gap-1"
    >
      <div className="flex flex-1 items-center gap-0.5">{children}</div>
      <span className="text-center text-[10px] leading-none whitespace-nowrap text-muted-foreground/80">
        {label}
      </span>
    </section>
  );
}

/**
 * A command button: icon beside its label, the 12px row the Home tab uses.
 * This viewer's commands are fewer than Excel's, and a command it cannot run
 * keeps its place, greyed, so the strip reads the same and lights up a tile at
 * a time as commands land.
 */
export function RibbonButton({
  icon,
  label,
  title,
  onClick,
  disabled = false,
  pressed,
}: {
  icon: ReactNode;
  label?: string;
  title?: string;
  onClick?: () => void;
  disabled?: boolean;
  pressed?: boolean;
}) {
  return (
    <Hint label={title ?? label ?? ""}>
      <Button
        size="sm"
        variant={pressed ? "secondary" : "ghost"}
        data-ribbon-button
        aria-label={title ?? label}
        aria-pressed={pressed}
        disabled={disabled}
        onClick={onClick}
        className="h-7 min-w-0 justify-start gap-1.5 rounded-[3px] px-2 text-xs font-normal"
      >
        <span className="flex shrink-0 items-center [&_svg]:size-[15px]!">{icon}</span>
        {label ? (
          <span data-ribbon-label className="truncate">
            {label}
          </span>
        ) : null}
      </Button>
    </Hint>
  );
}

/** The tall button: a large glyph over its label, for the commands that lead a band. */
export function RibbonLarge({
  icon,
  label,
  title,
  onClick,
  disabled = false,
  pressed,
}: {
  icon: ReactNode;
  label: string;
  title?: string;
  onClick?: () => void;
  disabled?: boolean;
  pressed?: boolean;
}) {
  return (
    <Hint label={title ?? label}>
      <Button
        size="sm"
        variant={pressed ? "secondary" : "ghost"}
        data-ribbon-large
        aria-label={title ?? label}
        aria-pressed={pressed}
        disabled={disabled}
        onClick={onClick}
        className="flex h-auto! min-h-[58px] min-w-14 flex-col items-center justify-center gap-1 rounded-[3px] px-2 text-xs font-normal"
      >
        <span className="flex items-center justify-center [&_svg]:size-[26px]!">{icon}</span>
        <span data-ribbon-label="large" className="flex h-9 w-11 items-center justify-center">
          <span className="line-clamp-3 text-center text-[11px] leading-none whitespace-normal">
            {label}
          </span>
        </span>
      </Button>
    </Hint>
  );
}

/** The tall button with a menu behind it, for the commands that open a list. */
export function RibbonLargeMenu({
  icon,
  label,
  title,
  disabled = false,
  caret = false,
  children,
}: {
  icon: ReactNode;
  label: string;
  title?: string;
  disabled?: boolean;
  /** The small caret Excel draws under the label of a menu button. */
  caret?: boolean;
  children?: ReactNode;
}) {
  const face = (
    <Button
      size="sm"
      variant="ghost"
      data-ribbon-large
      aria-label={title ?? label}
      disabled={disabled}
      className={cn(
        "flex h-auto! min-h-[58px] min-w-14 flex-col items-center justify-center gap-1 rounded-[3px] px-2 text-xs font-normal",
        caret && "relative",
      )}
    >
      <span className="flex items-center justify-center [&_svg]:size-[26px]!">{icon}</span>
      <span data-ribbon-label="large" className="flex h-9 w-11 items-center justify-center">
        <span className="line-clamp-3 text-center text-[11px] leading-none whitespace-normal">
          {label}
        </span>
      </span>
      {caret ? (
        <ChevronDown className="absolute bottom-0 left-1/2 size-3 -translate-x-1/2 opacity-60" />
      ) : null}
    </Button>
  );
  if (disabled || !children) {
    return <Hint label={title ?? label}>{face}</Hint>;
  }
  return (
    <DropdownMenu>
      <Hint label={title ?? label}>
        <DropdownMenuTrigger asChild>{face}</DropdownMenuTrigger>
      </Hint>
      <DropdownMenuContent data-ribbon-menu align="start" className="min-w-44">
        {children}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

/**
 * The tall button Excel splits in two: the face runs the command, and the
 * caret strip under the label opens the menu beside it. Ungroup is one — its
 * caret carries Clear Outline, which the face must not run.
 */
export function RibbonLargeSplit({
  icon,
  label,
  title,
  onClick,
  disabled = false,
  children,
}: {
  icon: ReactNode;
  label: string;
  title?: string;
  onClick: () => void;
  disabled?: boolean;
  children?: ReactNode;
}) {
  const face = (
    <div className="relative">
      <Hint label={title ?? label}>
        <Button
          size="sm"
          variant="ghost"
          data-ribbon-large
          aria-label={title ?? label}
          disabled={disabled}
          onClick={onClick}
          className="flex h-auto! min-h-[58px] min-w-14 flex-col items-center justify-center gap-1 rounded-[3px] px-2 text-xs font-normal"
        >
          <span className="flex items-center justify-center [&_svg]:size-[26px]!">{icon}</span>
          <span data-ribbon-label="large" className="flex h-9 w-11 items-center justify-center">
            <span className="line-clamp-3 text-center text-[11px] leading-none whitespace-normal">
              {label}
            </span>
          </span>
        </Button>
      </Hint>
      {!disabled && children ? (
        <DropdownMenuTrigger asChild>
          <button
            type="button"
            aria-label={title ?? label}
            tabIndex={-1}
            className="absolute inset-x-0 bottom-0 flex h-4 items-center justify-center text-muted-foreground/70 hover:text-foreground"
          >
            <ChevronDown className="size-3" />
          </button>
        </DropdownMenuTrigger>
      ) : null}
    </div>
  );
  if (disabled || !children) return face;
  return (
    <DropdownMenu>
      {face}
      <DropdownMenuContent data-ribbon-menu align="start" className="min-w-44">
        {children}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

/**
 * The same row with a menu behind it, for the commands Excel gives a caret.
 * A disabled one keeps the caret drawn but opens nothing.
 */
export function RibbonMenuButton({
  icon,
  label,
  title,
  disabled = false,
  compact = false,
  children,
}: {
  icon: ReactNode;
  label?: string;
  title?: string;
  disabled?: boolean;
  compact?: boolean;
  children?: ReactNode;
}) {
  const face = (
    <Button
      size="sm"
      variant="ghost"
      data-ribbon-button
      aria-label={title ?? label}
      disabled={disabled}
      className={cn(
        "h-7 min-w-0 justify-start gap-1.5 rounded-[3px] px-2 text-xs font-normal",
        compact && "h-5 gap-1 px-1.5 text-[10px] [&_svg]:size-3.5",
      )}
    >
      <span className="flex shrink-0 items-center [&_svg]:size-[15px]!">{icon}</span>
      {label ? (
        <span data-ribbon-label className="truncate">
          {label}
        </span>
      ) : null}
      <ChevronDown className="size-3 shrink-0 opacity-60" />
    </Button>
  );
  if (disabled || !children) {
    return <Hint label={title ?? label ?? ""}>{face}</Hint>;
  }
  return (
    <DropdownMenu>
      <Hint label={title ?? label ?? ""}>
        <DropdownMenuTrigger asChild>{face}</DropdownMenuTrigger>
      </Hint>
      <DropdownMenuContent data-ribbon-menu align="start" className="min-w-44">
        {children}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

/** An icon-only ribbon switch, the height of the rows beside it. */
export function RibbonIcon({
  pressed,
  onClick,
  title,
  disabled = false,
  children,
}: {
  pressed?: boolean;
  onClick?: () => void;
  title: string;
  disabled?: boolean;
  children: ReactNode;
}) {
  return (
    <Hint label={title}>
      <Button
        size="sm"
        variant={pressed ? "secondary" : "ghost"}
        className="h-7 w-7 rounded-[3px] p-0 [&_svg]:size-[15px]!"
        onClick={onClick}
        disabled={disabled}
        aria-pressed={pressed}
        aria-label={title}
      >
        {children}
      </Button>
    </Hint>
  );
}

/** A compact icon-and-word row, for the stack beside a large paste tile. */
export function RibbonSmall({
  icon,
  label,
  title,
  onClick,
  disabled = false,
  caret = false,
}: {
  icon: ReactNode;
  label: string;
  title?: string;
  onClick?: () => void;
  disabled?: boolean;
  /** The row opens a menu, as Excel's Copy does — draw its caret. */
  caret?: boolean;
}) {
  return (
    <Hint label={title ?? label}>
      <Button
        size="sm"
        variant="ghost"
        data-ribbon-button
        disabled={disabled}
        onClick={onClick}
        className="flex h-6 items-center justify-start gap-1.5 rounded-[2px] px-1.5 text-xs font-normal [&_svg]:size-[15px]!"
      >
        {icon}
        <span data-ribbon-label className="flex-1 text-left whitespace-nowrap">
          {label}
        </span>
        {caret ? <ChevronDown className="size-3 shrink-0 opacity-60" /> : null}
      </Button>
    </Hint>
  );
}

/** A ribbon combo box: the face Excel's font and number boxes wear. */
export function RibbonCombo({
  text,
  title,
  disabled = false,
  className,
}: {
  text: string;
  title: string;
  disabled?: boolean;
  className?: string;
}) {
  return (
    <Hint label={title}>
      <div
        aria-label={title}
        aria-disabled={disabled}
        className={cn(
          "flex h-7 min-w-14 items-center justify-between gap-1 rounded-[3px] border border-input px-2 text-xs",
          disabled && "opacity-50",
          className,
        )}
      >
        <span className="truncate">{text}</span>
        <ChevronDown className="size-3 shrink-0 opacity-60" />
      </div>
    </Hint>
  );
}

/**
 * A row of page layout's Scale to Fit group: the pictogram, the label, and the
 * box the value sits in. Written as `contents` so the rows of one group share
 * one grid — the labels differ in length and the boxes still line up, as
 * Excel's do.
 */
export function RibbonField({
  icon,
  label,
  value,
  spinner = false,
}: {
  icon: ReactNode;
  label: string;
  value: string;
  spinner?: boolean;
}) {
  return (
    <div className="contents">
      <span aria-hidden className="text-muted-foreground/70 [&>svg]:size-4">
        {icon}
      </span>
      <span className="text-[11px] leading-none whitespace-nowrap text-muted-foreground/80">
        {label}:
      </span>
      <span className="flex h-6 w-[86px] items-center justify-between gap-1 rounded-[2px] border border-input px-1.5 text-[11px] opacity-50">
        <span className="truncate">{value}</span>
        {spinner ? (
          <ChevronsUpDown className="size-3 shrink-0 opacity-60" />
        ) : (
          <ChevronDown className="size-3 shrink-0 opacity-60" />
        )}
      </span>
    </div>
  );
}

/** A check box in a ribbon group, drawn off until its command exists. */
export function RibbonCheck({
  label,
  checked = false,
  onClick,
  disabled = false,
}: {
  label?: string;
  checked?: boolean;
  onClick?: () => void;
  disabled?: boolean;
}) {
  const body = (
    <>
      <span
        aria-hidden
        className={cn(
          "flex size-3 items-center justify-center rounded-[2px] border border-input",
          checked && "border-foreground/60 bg-foreground/60",
          disabled && "opacity-50",
        )}
      >
        {checked ? <Check className="size-2 text-background" /> : null}
      </span>
      {label ?? null}
    </>
  );
  if (!onClick) {
    return (
      <span className="flex items-center gap-1.5 text-[11px] text-muted-foreground/70">{body}</span>
    );
  }
  return (
    <button
      type="button"
      disabled={disabled}
      onClick={onClick}
      aria-pressed={checked}
      className="flex items-center gap-1.5 text-[11px] text-muted-foreground/70 hover:text-foreground disabled:pointer-events-none disabled:opacity-60"
    >
      {body}
    </button>
  );
}

/** A ribbon button that reads as pressed, for the mini toolbar's toggles. */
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
        className="h-7 min-w-7 gap-1 px-1 text-xs"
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
  const { t } = useTranslation();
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
      aria-label={t("ribbon.fontSize")}
      className="h-7 w-11 rounded-[3px] border border-input bg-transparent px-1.5 text-xs tabular-nums outline-none focus-visible:border-ring"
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
              "h-7 justify-between gap-1 rounded-[3px] border border-input px-1.5 text-xs font-normal",
              compact ? "max-w-24" : "min-w-36 max-w-52",
            )}
          >
            <span className="truncate">{family ?? t("ribbon.defaultFont")}</span>
            <ChevronDown className="size-3 shrink-0 opacity-60" />
          </Button>
        </DropdownMenuTrigger>
      </Hint>
      <DropdownMenuContent
        data-ribbon-menu
        align="start"
        className="max-h-80 min-w-44 overflow-y-auto"
      >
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
          className="h-7 rounded-r-none px-1.5"
          onClick={() => onPick(color)}
        >
          <span className="flex flex-col items-center justify-center">
            <PaintBucket className="size-4" />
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
            <Button size="sm" variant="ghost" className="h-7 rounded-l-none px-0.5">
              <ChevronDown className="size-3" />
            </Button>
          </DropdownMenuTrigger>
        </Hint>
        <DropdownMenuContent data-ribbon-menu align="start" className="min-w-[13.5rem]">
          <ColorPalette variant="dropdown" current={color} onPick={onPick} />
        </DropdownMenuContent>
      </DropdownMenu>
    </div>
  );
}

/**
 * The borders control: the cell with its dashed rule and the caret beside it,
 * both greyed until borders have a command — the place Excel gives them.
 */
export function BordersSplit({ title }: { title: string }) {
  return (
    <div className="flex items-stretch">
      <Hint label={title}>
        <Button size="sm" variant="ghost" disabled className="h-7 rounded-r-none px-1.5">
          <svg
            viewBox="0 0 24 24"
            className="size-4"
            fill="none"
            stroke="currentColor"
            strokeWidth="1.6"
            strokeDasharray="2.2 2.2"
            aria-hidden
          >
            <rect x="3.5" y="3.5" width="17" height="17" rx="2" />
            <circle cx="12" cy="12" r="1.2" fill="currentColor" stroke="none" />
          </svg>
        </Button>
      </Hint>
      <Hint label={title}>
        <Button size="sm" variant="ghost" disabled className="h-7 rounded-l-none px-0.5">
          <ChevronDown className="size-3" />
        </Button>
      </Hint>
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
          className="h-7 rounded-r-none px-1.5"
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
            <span className="text-xs leading-none font-semibold">A</span>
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
              className="h-7 rounded-l-none px-0.5"
              aria-label={t("ribbon.moreFontColors")}
            >
              <ChevronDown className="size-3" />
            </Button>
          </DropdownMenuTrigger>
        </Hint>
        <DropdownMenuContent data-ribbon-menu align="start" className="min-w-[13.5rem]">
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
