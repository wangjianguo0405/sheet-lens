import {
  AlignCenter,
  AlignCenterVertical,
  AlignEndVertical,
  AlignLeft,
  AlignRight,
  AlignStartVertical,
  ArrowDown,
  ArrowDownAZ,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  Bold,
  ChevronDown,
  CircleDollarSign,
  ClipboardPaste,
  Copy,
  Crosshair,
  Eraser,
  Funnel,
  Grid2x2Plus,
  Grid2x2X,
  Italic,
  LayoutGrid,
  Paintbrush,
  Percent,
  Scissors,
  Search,
  Settings2,
  Sigma,
  Sparkles,
  SquareArrowDown,
  Strikethrough,
  Superscript,
  Table,
  TableCellsMerge,
  Underline,
  WrapText,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Hint } from "@/components/shared/Hint";
import { Button } from "@/components/ui/button";
import { DropdownMenuItem, DropdownMenuSeparator } from "@/components/ui/dropdown-menu";
import {
  BordersSplit,
  FillColorSplit,
  FontColorSplit,
  FontFamilySelect,
  Group,
  RibbonButton,
  RibbonCombo,
  RibbonIcon,
  RibbonLargeMenu,
  RibbonMenuButton,
  RibbonSmall,
  SizeBox,
} from "@/components/app/RibbonParts";
import { stepFontSizePx, type ActiveCellStyle, type CellFormat } from "@/lib/model/formats";

/** The Home tab: font, alignment and number groups wired to the reader's style. */
export function RibbonHome({
  activeStyle,
  fonts,
  onFormat,
  markColor,
  onMark,
  fontColor,
  onFontColor,
  filterOn,
  onToggleFilter,
  onFind,
  onGoTo,
}: {
  activeStyle: ActiveCellStyle | null;
  fonts: string[];
  /** Lays a font or alignment choice over the selection; null takes it off. */
  onFormat: (patch: CellFormat | null) => void;
  /** What the bucket fills with when it is pressed rather than its caret. */
  markColor: string;
  onMark: (fill: string | null) => void;
  /** What the font-colour button paints text with, likewise. */
  fontColor: string;
  /** Null is "Automatic": the reader's colour comes off the cell. */
  onFontColor: (color: string | null) => void;
  filterOn: boolean;
  /** Adds a filter over the current region, or takes the one in force away. */
  onToggleFilter: () => void;
  /** Opens the search panel, the ribbon's way into it. */
  onFind: () => void;
  /** Opens Go To, the same dialog Ctrl+G brings up. */
  onGoTo: () => void;
}) {
  const { t } = useTranslation();
  const style = activeStyle?.style ?? null;
  const family = activeStyle?.family ?? null;
  const horizontal = style?.horizontal ?? null;
  const vertical = style?.vertical ?? "bottom";

  return (
    <>
      <Group label={t("ribbon.clipboard")}>
        <Hint label={t("ribbon.paste")}>
          <Button
            size="sm"
            variant="ghost"
            aria-label={t("ribbon.paste")}
            data-ribbon-large
            disabled
            className="relative flex h-[58px] min-w-[56px] flex-col items-center justify-center gap-1 rounded-[3px] px-2 pb-2.5 text-xs leading-none font-normal"
          >
            <ClipboardPaste className="size-[26px]" />
            <span className="whitespace-nowrap">{t("ribbon.paste")}</span>
            <ChevronDown className="absolute bottom-0 left-1/2 size-3 -translate-x-1/2 opacity-60" />
          </Button>
        </Hint>
        <div className="flex flex-col justify-center gap-0.5">
          <RibbonSmall icon={<Scissors />} label={t("ribbon.cut")} disabled />
          <RibbonSmall icon={<Copy />} label={t("ribbon.copy")} disabled caret />
          <RibbonSmall icon={<Paintbrush />} label={t("ribbon.formatPainter")} disabled />
        </div>
      </Group>

      <Group label={t("ribbon.font")}>
        <div className="flex flex-col gap-0.5">
          <div className="flex items-center gap-0.5">
            <FontFamilySelect
              family={family}
              fonts={fonts}
              onPick={(value) => onFormat({ family: value })}
            />
            <SizeBox sizePx={activeStyle?.sizePx ?? 12} onPick={(sizePx) => onFormat({ sizePx })} />

            <RibbonIcon
              title={t("ribbon.increaseFont")}
              onClick={() => onFormat({ sizePx: stepFontSizePx(activeStyle?.sizePx ?? 12, 1) })}
            >
              <span className="flex items-baseline text-[11px] font-semibold">
                A<ArrowUp className="size-2.5" />
              </span>
            </RibbonIcon>
            <RibbonIcon
              title={t("ribbon.decreaseFont")}
              onClick={() => onFormat({ sizePx: stepFontSizePx(activeStyle?.sizePx ?? 12, -1) })}
            >
              <span className="flex items-baseline text-[11px] font-semibold">
                A<ArrowDown className="size-2.5" />
              </span>
            </RibbonIcon>
          </div>

          <div className="flex items-center gap-0.5">
            <RibbonIcon
              pressed={style?.bold ?? false}
              onClick={() => onFormat({ bold: !(style?.bold ?? false) })}
              title={t("ribbon.bold")}
            >
              <Bold />
            </RibbonIcon>
            <RibbonIcon
              pressed={style?.italic ?? false}
              onClick={() => onFormat({ italic: !(style?.italic ?? false) })}
              title={t("ribbon.italic")}
            >
              <Italic />
            </RibbonIcon>
            <RibbonIcon
              pressed={style?.underline === "single" || style?.underline === "double"}
              onClick={() => onFormat({ underline: style?.underline ? null : "single" })}
              title={t("ribbon.underline")}
            >
              <Underline />
            </RibbonIcon>
            <RibbonIcon
              pressed={style?.strike ?? false}
              onClick={() => onFormat({ strike: !(style?.strike ?? false) })}
              title={t("ribbon.strike")}
            >
              <Strikethrough />
            </RibbonIcon>
            <RibbonIcon title={t("ribbon.superscript")} disabled>
              <Superscript />
            </RibbonIcon>

            <BordersSplit title={t("ribbon.borders")} />
            <FillColorSplit color={markColor} onPick={onMark} />
            <FontColorSplit color={fontColor} onPick={onFontColor} />
          </div>
        </div>
      </Group>

      <Group label={t("ribbon.align")}>
        <div className="flex items-center gap-1">
          <div className="flex flex-col gap-0.5">
            <div className="flex items-center gap-0.5">
              <RibbonIcon
                pressed={vertical === "top"}
                onClick={() => onFormat({ vertical: "top" })}
                title={t("ribbon.alignTop")}
              >
                <AlignStartVertical />
              </RibbonIcon>
              <RibbonIcon
                pressed={vertical === "middle"}
                onClick={() => onFormat({ vertical: "middle" })}
                title={t("ribbon.alignMiddle")}
              >
                <AlignCenterVertical />
              </RibbonIcon>
              <RibbonIcon
                pressed={vertical === "bottom"}
                onClick={() => onFormat({ vertical: "bottom" })}
                title={t("ribbon.alignBottom")}
              >
                <AlignEndVertical />
              </RibbonIcon>
            </div>

            <div className="flex items-center gap-0.5">
              <RibbonIcon
                pressed={horizontal === "left"}
                onClick={() => onFormat({ horizontal: "left" })}
                title={t("ribbon.alignLeft")}
              >
                <AlignLeft />
              </RibbonIcon>
              <RibbonIcon
                pressed={horizontal === "center"}
                onClick={() => onFormat({ horizontal: "center" })}
                title={t("ribbon.alignCenter")}
              >
                <AlignCenter />
              </RibbonIcon>
              <RibbonIcon
                pressed={horizontal === "right"}
                onClick={() => onFormat({ horizontal: "right" })}
                title={t("ribbon.alignRight")}
              >
                <AlignRight />
              </RibbonIcon>
            </div>
          </div>

          <span aria-hidden className="h-[58px] w-px bg-border" />

          <div className="flex flex-col gap-0.5">
            <RibbonButton
              icon={<WrapText />}
              label={t("ribbon.wrap")}
              pressed={style?.wrap ?? false}
              onClick={() => onFormat({ wrap: !(style?.wrap ?? false) })}
            />
            <RibbonMenuButton icon={<TableCellsMerge />} label={t("ribbon.mergeCells")} disabled />
          </div>
        </div>
      </Group>

      <Group label={t("ribbon.number")}>
        <div className="flex flex-col gap-0.5 self-stretch">
          <RibbonCombo
            text={t("ribbon.general")}
            title={t("ribbon.numberFormat")}
            disabled
            className="w-full"
          />
          <div className="flex flex-1 items-center gap-0.5">
            <RibbonMenuButton icon={<CircleDollarSign />} title={t("ribbon.currency")} disabled />
            <RibbonIcon title={t("ribbon.percent")} disabled>
              <Percent />
            </RibbonIcon>
            <RibbonIcon title={t("ribbon.comma")} disabled>
              <span className="text-[11px] font-semibold">,</span>
            </RibbonIcon>
            <span aria-hidden className="mx-0.5 h-5 w-px bg-border" />
            <RibbonIcon title={t("ribbon.decreaseDecimal")} disabled>
              <span className="flex items-center text-[10px] font-semibold tabular-nums">
                <ArrowLeft className="size-2.5" />
                .00
              </span>
            </RibbonIcon>
            <RibbonIcon title={t("ribbon.increaseDecimal")} disabled>
              <span className="flex items-center text-[10px] font-semibold tabular-nums">
                .00
                <ArrowRight className="size-2.5" />
              </span>
            </RibbonIcon>
          </div>
        </div>
      </Group>

      <Group label={t("ribbon.styles")}>
        <div className="flex flex-col gap-0.5">
          <RibbonMenuButton
            icon={<Sparkles />}
            label={t("ribbon.conditionalFormatting")}
            compact
            disabled
          />
          <RibbonMenuButton icon={<Table />} label={t("ribbon.tableStyles")} compact disabled />
          <RibbonMenuButton icon={<LayoutGrid />} label={t("ribbon.cellStyles")} compact disabled />
        </div>
      </Group>

      <Group label={t("ribbon.cells")}>
        <div className="flex flex-col gap-0.5">
          <RibbonMenuButton icon={<Grid2x2Plus />} label={t("ribbon.insert")} compact disabled />
          <RibbonMenuButton icon={<Grid2x2X />} label={t("ribbon.delete")} compact disabled />
          <RibbonMenuButton icon={<Settings2 />} label={t("ribbon.format")} compact disabled />
        </div>
      </Group>

      <Group label={t("ribbon.editing")}>
        <div className="grid gap-0.5">
          <RibbonSmall icon={<Sigma />} label={t("ribbon.autoSum")} caret disabled />
          <RibbonSmall icon={<SquareArrowDown />} label={t("ribbon.fill")} caret disabled />
          <RibbonSmall icon={<Eraser />} label={t("ribbon.clear")} caret disabled />
        </div>

        <RibbonLargeMenu icon={<ArrowDownAZ />} label={t("ribbon.sortFilter")} caret>
          <DropdownMenuItem className="text-xs" icon={<ArrowUp />} disabled>
            {t("ribbon.sortAsc")}
          </DropdownMenuItem>
          <DropdownMenuItem className="text-xs" icon={<ArrowDown />} disabled>
            {t("ribbon.sortDesc")}
          </DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem className="text-xs" icon={<Funnel />} onSelect={onToggleFilter}>
            {filterOn ? t("ribbon.clearFilter") : t("ribbon.filter")}
          </DropdownMenuItem>
        </RibbonLargeMenu>

        <RibbonLargeMenu icon={<Search />} label={t("ribbon.findSelect")} caret>
          <DropdownMenuItem className="text-xs" icon={<Search />} onSelect={onFind}>
            {t("ribbon.find")}
          </DropdownMenuItem>
          <DropdownMenuItem className="text-xs" icon={<Crosshair />} onSelect={onGoTo}>
            {t("ribbon.goTo")}
          </DropdownMenuItem>
        </RibbonLargeMenu>
      </Group>
    </>
  );
}
