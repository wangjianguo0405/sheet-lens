import {
  Activity,
  BarChart3,
  CalendarDays,
  ChartSpline,
  FunctionSquare,
  Image,
  Link2,
  MessageSquarePlus,
  Omega,
  PanelTop,
  Scan,
  Shapes,
  SlidersHorizontal,
  Sparkles,
  SquareCheck,
  Table,
  Table2,
  TableProperties,
  TextCursorInput,
  Type,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Group, RibbonLarge, RibbonMenuButton } from "@/components/app/RibbonParts";

/** The Insert tab; every command on it is a greyed placeholder for now. */
export function RibbonInsert() {
  const { t } = useTranslation();
  return (
    <>
      <Group label={t("ribbon.table")}>
        <RibbonLarge icon={<Table2 />} label={t("ribbon.pivotTable")} disabled />
        <RibbonLarge icon={<TableProperties />} label={t("ribbon.pivotTableEdit")} disabled />
        <RibbonLarge icon={<Table />} label={t("ribbon.table")} disabled />
      </Group>
      <Group label={t("ribbon.illustrations")}>
        <RibbonLarge icon={<Image />} label={t("ribbon.picture")} disabled />
        <div className="flex flex-col gap-0.5 self-start pt-0.5">
          <RibbonMenuButton icon={<Shapes />} label={t("ribbon.shapes")} compact disabled />
          <RibbonMenuButton icon={<Sparkles />} label={t("ribbon.icons")} compact disabled />
          <RibbonMenuButton icon={<Scan />} label={t("ribbon.screenshot")} compact disabled />
        </div>
      </Group>
      <Group label={t("ribbon.checkbox")}>
        <RibbonLarge icon={<SquareCheck />} label={t("ribbon.checkbox")} disabled />
      </Group>
      <Group label={t("ribbon.charts")}>
        <RibbonLarge icon={<BarChart3 />} label={t("ribbon.recommendedCharts")} disabled />
        <RibbonLarge icon={<ChartSpline />} label={t("ribbon.pivotChart")} disabled />
      </Group>
      <Group label={t("ribbon.sparklines")}>
        <RibbonLarge icon={<Activity />} label={t("ribbon.sparklines")} disabled />
      </Group>
      <Group label={t("ribbon.filterTools")}>
        <RibbonLarge icon={<SlidersHorizontal />} label={t("ribbon.slicer")} disabled />
        <RibbonLarge icon={<CalendarDays />} label={t("ribbon.timeline")} disabled />
      </Group>
      <Group label={t("ribbon.links")}>
        <RibbonLarge icon={<Link2 />} label={t("ribbon.hyperlink")} disabled />
      </Group>
      <Group label={t("ribbon.comments")}>
        <RibbonLarge icon={<MessageSquarePlus />} label={t("ribbon.newComment")} disabled />
      </Group>
      <Group label={t("ribbon.textTools")}>
        <RibbonLarge icon={<Type />} label={t("ribbon.textBox")} disabled />
        <RibbonLarge icon={<PanelTop />} label={t("ribbon.headerFooter")} disabled />
        <RibbonLarge icon={<TextCursorInput />} label={t("ribbon.wordArt")} disabled />
      </Group>
      <Group label={t("ribbon.symbols")}>
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.equation")} disabled />
        <RibbonLarge icon={<Omega />} label={t("ribbon.symbol")} disabled />
      </Group>
    </>
  );
}
