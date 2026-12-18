import {
  ArrowDownUp,
  Calculator,
  Columns3,
  CopyX,
  Eraser,
  FileText,
  Funnel,
  Grid2x2Plus,
  Grid2x2X,
  LineChart,
  Link2,
  ListMinus,
  ListPlus,
  Merge,
  RefreshCw,
  RotateCw,
  Rows3,
  ShieldCheck,
  Sigma,
  SlidersHorizontal,
  SplitSquareHorizontal,
  Table2,
  Ungroup,
  Zap,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import {
  Group,
  RibbonLarge,
  RibbonLargeMenu,
  RibbonLargeSplit,
  RibbonSmall,
} from "@/components/app/RibbonParts";
import { DropdownMenuItem, DropdownMenuSeparator } from "@/components/ui/dropdown-menu";

/** The Data tab: the filter switch and the outline group commands. */
export function RibbonData({
  filterOn,
  onToggleFilter,
  onGroup,
}: {
  filterOn: boolean;
  /** Adds a filter over the current region, or takes the one in force away. */
  onToggleFilter: () => void;
  onGroup: (action: "rows" | "cols" | "ungroup") => void;
}) {
  const { t } = useTranslation();
  return (
    <>
      <Group label={t("ribbon.pivotTable")}>
        <RibbonLarge icon={<Table2 />} label={t("ribbon.pivotTable")} disabled />
        <RibbonLarge icon={<RefreshCw />} label={t("ribbon.refresh")} disabled />
      </Group>
      <Group label={t("ribbon.getData")}>
        <RibbonLarge icon={<FileText />} label={t("ribbon.fromText")} disabled />
        <RibbonLarge icon={<Merge />} label={t("ribbon.mergeWorkbooks")} disabled />
        <RibbonLarge icon={<RefreshCw />} label={t("ribbon.refreshAll")} disabled />
        <RibbonLarge icon={<Link2 />} label={t("ribbon.queriesConnections")} disabled />
      </Group>
      <Group label={t("ribbon.sortFilter")}>
        <RibbonLarge icon={<ArrowDownUp />} label={t("ribbon.sort")} disabled />
        <RibbonLarge
          icon={<Funnel />}
          label={filterOn ? t("ribbon.clearFilter") : t("ribbon.filter")}
          pressed={filterOn}
          onClick={onToggleFilter}
        />
        <RibbonLarge icon={<Eraser />} label={t("ribbon.clear")} disabled />
        <RibbonLarge icon={<RotateCw />} label={t("ribbon.reapply")} disabled />
        <RibbonLarge icon={<SlidersHorizontal />} label={t("ribbon.advanced")} disabled />
      </Group>
      <Group label={t("ribbon.dataTools")}>
        <RibbonLarge icon={<SplitSquareHorizontal />} label={t("ribbon.textToColumns")} disabled />
        <RibbonLarge icon={<Zap />} label={t("ribbon.flashFill")} disabled />
        <RibbonLarge icon={<CopyX />} label={t("ribbon.removeDuplicates")} disabled />
        <RibbonLarge icon={<ShieldCheck />} label={t("ribbon.dataValidation")} disabled />
        <RibbonLarge icon={<Calculator />} label={t("ribbon.consolidate")} disabled />
        <RibbonLarge icon={<LineChart />} label={t("ribbon.whatIf")} disabled />
      </Group>
      <Group label={t("ribbon.outline")}>
        <RibbonLargeMenu icon={<Grid2x2Plus />} label={t("ribbon.group")} caret>
          <DropdownMenuItem className="text-xs" icon={<Rows3 />} onSelect={() => onGroup("rows")}>
            {t("ribbon.groupRows")}
          </DropdownMenuItem>
          <DropdownMenuItem
            className="text-xs"
            icon={<Columns3 />}
            onSelect={() => onGroup("cols")}
          >
            {t("ribbon.groupCols")}
          </DropdownMenuItem>
          <DropdownMenuSeparator />
          <DropdownMenuItem
            className="text-xs"
            icon={<Ungroup />}
            onSelect={() => onGroup("ungroup")}
          >
            {t("ribbon.ungroup")}
          </DropdownMenuItem>
        </RibbonLargeMenu>
        <RibbonLargeSplit
          icon={<Grid2x2X />}
          label={t("ribbon.ungroup")}
          onClick={() => onGroup("ungroup")}
        >
          <DropdownMenuItem
            className="text-xs"
            icon={<Ungroup />}
            onSelect={() => onGroup("ungroup")}
          >
            {t("ribbon.ungroup")}
          </DropdownMenuItem>
          <DropdownMenuItem className="text-xs" icon={<Eraser />} disabled>
            {t("ribbon.clearOutline")}
          </DropdownMenuItem>
        </RibbonLargeSplit>
        <RibbonLarge icon={<Sigma />} label={t("ribbon.subtotal")} disabled />
        <div className="w-px self-stretch bg-border" />
        <div className="flex flex-col justify-center gap-0.5">
          <RibbonSmall icon={<ListPlus />} label={t("ribbon.showDetail")} disabled />
          <RibbonSmall icon={<ListMinus />} label={t("ribbon.hideDetail")} disabled />
        </div>
      </Group>
    </>
  );
}
