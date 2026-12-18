import {
  BookOpen,
  FileSpreadsheet,
  Languages,
  Lock,
  MessageSquare,
  MessageSquarePlus,
  Shield,
  SpellCheck,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Group, RibbonLarge } from "@/components/app/RibbonParts";

/** The Review tab; every command on it is a greyed placeholder for now. */
export function RibbonReview() {
  const { t } = useTranslation();
  return (
    <>
      <Group label={t("ribbon.proofing")}>
        <RibbonLarge icon={<SpellCheck />} label={t("ribbon.spelling")} disabled />
        <RibbonLarge icon={<BookOpen />} label={t("ribbon.thesaurus")} disabled />
        <RibbonLarge icon={<FileSpreadsheet />} label={t("ribbon.workbookStats")} disabled />
      </Group>
      <Group label={t("ribbon.comments")}>
        <RibbonLarge icon={<MessageSquarePlus />} label={t("ribbon.newComment")} disabled />
        <RibbonLarge icon={<MessageSquare />} label={t("ribbon.showComments")} disabled />
      </Group>
      <Group label={t("ribbon.protect")}>
        <RibbonLarge icon={<Lock />} label={t("ribbon.protectSheet")} disabled />
        <RibbonLarge icon={<Shield />} label={t("ribbon.protectWorkbook")} disabled />
      </Group>
      <Group label={t("ribbon.language")}>
        <RibbonLarge icon={<Languages />} label={t("ribbon.translate")} disabled />
      </Group>
    </>
  );
}
