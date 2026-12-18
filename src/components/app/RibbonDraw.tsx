import {
  Eraser,
  FunctionSquare,
  Highlighter,
  LassoSelect,
  MousePointer2,
  Pen,
  PenTool,
  Shapes,
  Trash2,
  X,
} from "lucide-react";
import { type ReactNode } from "react";
import { useTranslation } from "react-i18next";

import { Group, RibbonButton, RibbonLarge } from "@/components/app/RibbonParts";

/** A greyed command: the place it will take, waiting for its command. */
function tile(icon: ReactNode, label: string) {
  return <RibbonButton icon={icon} label={label} disabled />;
}

/** The Draw tab; every command on it is a greyed placeholder for now. */
export function RibbonDraw() {
  const { t } = useTranslation();
  return (
    <>
      <Group label={t("ribbon.drawTools")}>
        <RibbonLarge icon={<Pen />} label={t("ribbon.pen")} disabled />
        <RibbonLarge icon={<Eraser />} label={t("ribbon.eraser")} disabled />
        <RibbonLarge icon={<LassoSelect />} label={t("ribbon.lasso")} disabled />
      </Group>
      <Group label={t("ribbon.selectGroup")}>
        {tile(<MousePointer2 />, t("ribbon.selectObjects"))}
      </Group>
      <Group label={t("ribbon.pens")}>
        <RibbonLarge icon={<Highlighter />} label={t("ribbon.highlighter")} disabled />
        <RibbonLarge icon={<PenTool />} label={t("ribbon.inkPen")} disabled />
      </Group>
      <Group label={t("ribbon.convert")}>
        {tile(<Shapes />, t("ribbon.inkToShape"))}
        {tile(<FunctionSquare />, t("ribbon.inkToMath"))}
      </Group>
      <Group label={t("ribbon.inkActions")}>
        {tile(<Trash2 />, t("ribbon.clearInk"))}
        {tile(<X />, t("ribbon.exitDrawing"))}
      </Group>
    </>
  );
}
