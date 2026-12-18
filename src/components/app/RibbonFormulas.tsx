import {
  AlertCircle,
  ArrowDown,
  ArrowUp,
  BookMarked,
  Bookmark,
  Calculator,
  FunctionSquare,
  RefreshCw,
  Sigma,
  Tag,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Group, RibbonLarge } from "@/components/app/RibbonParts";

/** The Formulas tab; every command on it is a greyed placeholder for now. */
export function RibbonFormulas() {
  const { t } = useTranslation();
  return (
    <>
      <Group label={t("ribbon.functionLibrary")}>
        <RibbonLarge icon={<Sigma />} label={t("ribbon.autoSum")} disabled />
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.insertFunction")} disabled />
        <RibbonLarge icon={<BookMarked />} label={t("ribbon.recentFunctions")} disabled />
      </Group>
      <Group label={t("ribbon.definedNames")}>
        <RibbonLarge icon={<Bookmark />} label={t("ribbon.nameManager")} disabled />
        <RibbonLarge icon={<Tag />} label={t("ribbon.defineName")} disabled />
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.useInFormula")} disabled />
      </Group>
      <Group label={t("ribbon.formulaAuditing")}>
        <RibbonLarge icon={<ArrowUp />} label={t("ribbon.tracePrecedents")} disabled />
        <RibbonLarge icon={<ArrowDown />} label={t("ribbon.traceDependents")} disabled />
        <RibbonLarge icon={<FunctionSquare />} label={t("ribbon.showFormulas")} disabled />
        <RibbonLarge icon={<AlertCircle />} label={t("ribbon.errorChecking")} disabled />
      </Group>
      <Group label={t("ribbon.calculation")}>
        <RibbonLarge icon={<Calculator />} label={t("ribbon.calculationOptions")} disabled />
        <RibbonLarge icon={<RefreshCw />} label={t("ribbon.calculateNow")} disabled />
      </Group>
    </>
  );
}
