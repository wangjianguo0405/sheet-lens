import {
  BetweenHorizontalStart,
  File,
  ListOrdered,
  MoveHorizontal,
  MoveVertical,
  Paintbrush,
  Palette,
  Printer,
  RectangleHorizontal,
  Ruler,
  Scaling,
  Type,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Group, RibbonCheck, RibbonField, RibbonLarge } from "@/components/app/RibbonParts";
import type { PageSetup } from "@/lib/data/excel";

/** The Page Layout tab: Scale to Fit and the sheet options shared with View. */
export function RibbonPageLayout({
  pageSetup,
  showGrid,
  onToggleGridLines,
  showHeadings,
  onToggleHeadings,
}: {
  /** The page setup of the sheet on screen, for the Scale to Fit group. */
  pageSetup: PageSetup | null;
  /**
   * Whether the sheet on screen shows Excel's gridlines and row/column
   * headings. View > Show and Page Layout > Sheet Options are the same two
   * switches, so both groups read and flip these.
   */
  showGrid: boolean;
  onToggleGridLines: () => void;
  showHeadings: boolean;
  onToggleHeadings: () => void;
}) {
  const { t } = useTranslation();
  /**
   * Scale to Fit's three values, as the sheet on screen has them: a width or
   * height is a page count only while fit-to-page is on, and the percentage is
   * the paper scale the file carries.
   */
  const fitPages = (count: number) => t("ribbon.pageCount", { count });
  const widthValue =
    pageSetup?.fitToPage && pageSetup.fitToWidth > 0
      ? fitPages(pageSetup.fitToWidth)
      : t("ribbon.automatic");
  const heightValue =
    pageSetup?.fitToPage && pageSetup.fitToHeight > 0
      ? fitPages(pageSetup.fitToHeight)
      : t("ribbon.automatic");
  const scaleValue = `${pageSetup?.scale ?? 100}%`;

  return (
    <>
      <Group label={t("ribbon.themes")}>
        <RibbonLarge icon={<Palette />} label={t("ribbon.theme")} disabled />
        <RibbonLarge icon={<Paintbrush />} label={t("ribbon.themeColors")} disabled />
        <RibbonLarge icon={<Type />} label={t("ribbon.themeFonts")} disabled />
      </Group>
      <Group label={t("ribbon.pageSetup")}>
        <RibbonLarge icon={<Ruler />} label={t("ribbon.margins")} disabled />
        <RibbonLarge icon={<RectangleHorizontal />} label={t("ribbon.orientation")} disabled />
        <RibbonLarge icon={<File />} label={t("ribbon.paperSize")} disabled />
        <RibbonLarge icon={<Printer />} label={t("ribbon.printArea")} disabled />
        <RibbonLarge icon={<BetweenHorizontalStart />} label={t("ribbon.breaks")} disabled />
        <RibbonLarge icon={<ListOrdered />} label={t("ribbon.printTitles")} disabled />
      </Group>
      <Group label={t("ribbon.scaleToFit")}>
        <div className="grid grid-cols-[1rem_auto_auto] items-center gap-x-1.5 gap-y-0.5">
          <RibbonField icon={<MoveHorizontal />} label={t("ribbon.width")} value={widthValue} />
          <RibbonField icon={<MoveVertical />} label={t("ribbon.height")} value={heightValue} />
          <RibbonField
            icon={<Scaling />}
            label={t("ribbon.scalePercent")}
            value={scaleValue}
            spinner
          />
        </div>
      </Group>
      <Group label={t("ribbon.sheetOptions")}>
        <div className="flex items-stretch gap-2">
          <div className="flex flex-col items-start gap-1">
            <span className="text-[10px] leading-none text-muted-foreground/80">
              {t("ribbon.gridlines")}
            </span>
            <RibbonCheck
              label={t("ribbon.checkView")}
              checked={showGrid}
              onClick={onToggleGridLines}
            />
            <RibbonCheck label={t("ribbon.checkPrint")} />
          </div>
          <div className="w-px bg-border" />
          <div className="flex flex-col items-start gap-1">
            <span className="text-[10px] leading-none text-muted-foreground/80">
              {t("ribbon.headings")}
            </span>
            <RibbonCheck
              label={t("ribbon.checkView")}
              checked={showHeadings}
              onClick={onToggleHeadings}
            />
            <RibbonCheck label={t("ribbon.checkPrint")} />
          </div>
        </div>
      </Group>
    </>
  );
}
