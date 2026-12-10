import { useEffect, useState } from "react";
import {
  AlignCenter,
  AlignCenterVertical,
  AlignEndVertical,
  AlignLeft,
  AlignRight,
  AlignStartVertical,
  Bold,
  ChevronDown,
  Columns3,
  Crosshair,
  FolderTree,
  Italic,
  ListFilter,
  ListTree,
  PanelBottom,
  PanelLeft,
  Redo2,
  Rows3,
  Snowflake,
  SplitSquareHorizontal,
  Underline,
  Undo2,
  Ungroup,
  WrapText,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Button } from "@/components/ui/button";
import { Hint } from "@/components/shared/Hint";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import type { ActiveCellStyle, CellFormat } from "@/lib/model/formats";
import type { Point } from "@/lib/core/geometry";
import { listFonts } from "@/lib/data/fonts";
import { cn } from "@/lib/ui/utils";
import {
  FONT_FAMILIES,
  FillColorSplit,
  FontColorSplit,
  FontFamilySelect,
  Group,
  SizeBox,
  Toggle,
} from "@/components/app/RibbonParts";
import { MiniToolbar } from "@/components/app/MiniToolbar";

interface RibbonProps {
  /** The session's own edits, taken back and put again; greyed when empty. */
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
  sidebarOpen: boolean;
  onToggleSidebar: () => void;
  /** Whether the reader's folder tree sits beside the sheet list, and its switch. */
  fileTreeOpen: boolean;
  onToggleFileTree: () => void;
  sheetTabsOpen: boolean;
  onToggleSheetTabs: () => void;
  /** Shades the selection, or lifts the shading off it when `fill` is null. */
  onMark: (fill: string | null) => void;
  /** What the bucket fills with when it is pressed rather than its caret. */
  markColor: string;
  /** What the font-colour button paints text with, likewise. */
  fontColor: string;
  /** Null is "Automatic": the reader's colour comes off the cell. */
  onFontColor: (color: string | null) => void;
  /** The active cell's style, as the font and alignment groups show it. */
  activeStyle: ActiveCellStyle | null;
  /** Lays a font or alignment choice over the selection; null takes it off. */
  onFormat: (patch: CellFormat | null) => void;
  /** Whether any frozen band is in force, the file's included. */
  frozen: boolean;
  onToggleFreeze: () => void;
  splitOn: boolean;
  onToggleSplit: () => void;
  filterOn: boolean;
  /** Adds a filter over the current region, or takes the one in force away. */
  onToggleFilter: () => void;
  onGroup: (action: "rows" | "cols" | "ungroup") => void;
  /** Whether the cursor's row and column are washed, and the switch for it. */
  focusCell: boolean;
  onToggleFocusCell: () => void;
  /** Where a cell's right-click put the mini toolbar, or null when it is away. */
  miniToolbar: Point | null;
  onCloseMiniToolbar: () => void;
}

/**
 * The ribbon under the file tabs: what can be done to the sheet on screen.
 *
 * Excel's ribbon is a strip of labelled groups, and this is a short version of
 * one. It only exists while a workbook is open — a start page has nothing to
 * format — and everything it changes is the app's own, never the file's.
 *
 * The controls themselves live in `RibbonParts`, and the floating strip a
 * cell's right-click brings up in `MiniToolbar`; this file lays the groups out
 * and feeds them the reader's current style.
 */
export function Ribbon({
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  sidebarOpen,
  onToggleSidebar,
  fileTreeOpen,
  onToggleFileTree,
  sheetTabsOpen,
  onToggleSheetTabs,
  onMark,
  markColor,
  fontColor,
  onFontColor,
  activeStyle,
  onFormat,
  frozen,
  onToggleFreeze,
  splitOn,
  onToggleSplit,
  filterOn,
  onToggleFilter,
  onGroup,
  focusCell,
  onToggleFocusCell,
  miniToolbar,
  onCloseMiniToolbar,
}: RibbonProps) {
  const { t } = useTranslation();

  const style = activeStyle?.style ?? null;
  const family = activeStyle?.family ?? null;
  const horizontal = style?.horizontal ?? null;
  const vertical = style?.vertical ?? "bottom";
  /**
   * What the machine actually has, asked for once. The built-in list stands
   * until the answer arrives, and for good if there is none.
   */
  const [installedFonts, setInstalledFonts] = useState<string[]>([]);
  useEffect(() => {
    let cancelled = false;
    void listFonts()
      .then((names) => {
        if (!cancelled && names.length > 0) setInstalledFonts(names);
      })
      .catch(() => {
        // Nothing to say: the list below is still a usable one.
      });
    return () => {
      cancelled = true;
    };
  }, []);
  const families = installedFonts.length > 0 ? installedFonts : FONT_FAMILIES;
  const fonts = family && !families.includes(family) ? [family, ...families] : families;

  return (
    <div
      data-ribbon
      className="flex shrink-0 items-stretch gap-1 overflow-x-auto border-b border-border bg-muted/20 px-2 py-1"
    >
      {/* Undo and redo of the session's own edits. Excel keeps the pair on its
          quick-access bar; here the ribbon is the strip in reach, so they lead
          it. Nothing is written to the workbook either way. */}
      <Group label={t("ribbon.edit")}>
        <Hint label={t("toolbar.undo")}>
          <Button
            size="sm"
            variant="ghost"
            className="h-6 min-w-6 px-1"
            aria-label={t("toolbar.undo")}
            disabled={!canUndo}
            onClick={onUndo}
          >
            <Undo2 className="size-3.5" />
          </Button>
        </Hint>
        <Hint label={t("toolbar.redo")}>
          <Button
            size="sm"
            variant="ghost"
            className="h-6 min-w-6 px-1"
            aria-label={t("toolbar.redo")}
            disabled={!canRedo}
            onClick={onRedo}
          >
            <Redo2 className="size-3.5" />
          </Button>
        </Hint>
      </Group>

      <Group label={t("ribbon.view")}>
        <Toggle
          pressed={fileTreeOpen}
          onClick={onToggleFileTree}
          title={fileTreeOpen ? t("toolbar.hideFileTree") : t("toolbar.showFileTree")}
        >
          <FolderTree className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={sidebarOpen}
          onClick={onToggleSidebar}
          title={sidebarOpen ? t("toolbar.hideSheetList") : t("toolbar.showSheetList")}
        >
          <PanelLeft className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={sheetTabsOpen}
          onClick={onToggleSheetTabs}
          title={sheetTabsOpen ? t("toolbar.hideSheetTabs") : t("toolbar.showSheetTabs")}
        >
          <PanelBottom className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={frozen}
          onClick={onToggleFreeze}
          title={frozen ? t("ribbon.unfreeze") : t("ribbon.freeze")}
        >
          <Snowflake className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={splitOn}
          onClick={onToggleSplit}
          title={splitOn ? t("ribbon.unsplit") : t("ribbon.split")}
        >
          <SplitSquareHorizontal className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={focusCell}
          onClick={onToggleFocusCell}
          title={focusCell ? t("ribbon.focusCellOff") : t("ribbon.focusCell")}
        >
          <Crosshair className="size-3.5" />
        </Toggle>
      </Group>

      {/* Excel's Font group: the face, the size, and the three switches. */}
      <Group label={t("ribbon.font")}>
        <FontFamilySelect
          family={family}
          fonts={fonts}
          onPick={(value) => onFormat({ family: value })}
        />

        <SizeBox sizePx={activeStyle?.sizePx ?? 12} onPick={(sizePx) => onFormat({ sizePx })} />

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

        {/* Excel keeps the fill bucket in the Font group, ahead of the font
            colour; its colours are the app's own and never touch the file. */}
        <FillColorSplit color={markColor} onPick={onMark} />

        {/* The colour is the font's, which is why it sits in this group. */}
        <FontColorSplit color={fontColor} onPick={onFontColor} />
      </Group>

      {/* Alignment, split the way Excel splits it: across, then down. */}
      <Group label={t("ribbon.align")}>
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
          pressed={vertical === "top"}
          onClick={() => onFormat({ vertical: "top" })}
          title={t("ribbon.alignTop")}
        >
          <AlignStartVertical className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={vertical === "middle"}
          onClick={() => onFormat({ vertical: "middle" })}
          title={t("ribbon.alignMiddle")}
        >
          <AlignCenterVertical className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={vertical === "bottom"}
          onClick={() => onFormat({ vertical: "bottom" })}
          title={t("ribbon.alignBottom")}
        >
          <AlignEndVertical className="size-3.5" />
        </Toggle>
        <Toggle
          pressed={style?.wrap ?? false}
          onClick={() => onFormat({ wrap: !(style?.wrap ?? false) })}
          title={t("ribbon.wrap")}
        >
          <WrapText className="size-3.5" />
        </Toggle>
      </Group>

      {/* Data: the filter switch and the outline groups, where Excel keeps
          them. Both are session-only, like everything else on this strip. */}
      <Group label={t("ribbon.data")}>
        <Toggle
          pressed={filterOn}
          onClick={onToggleFilter}
          title={filterOn ? t("ribbon.clearFilter") : t("ribbon.filter")}
        >
          <ListFilter className="size-3.5" />
        </Toggle>

        <DropdownMenu>
          <Hint label={t("ribbon.group")}>
            <DropdownMenuTrigger asChild>
              <Button
                size="sm"
                variant="ghost"
                className={cn("h-6 gap-1 px-1.5 text-[11px] font-normal")}
              >
                <ListTree className="size-3.5" />
                <ChevronDown className="size-3" />
              </Button>
            </DropdownMenuTrigger>
          </Hint>
          <DropdownMenuContent align="start" className="min-w-40">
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
          </DropdownMenuContent>
        </DropdownMenu>
      </Group>
      {miniToolbar && (
        <MiniToolbar
          at={miniToolbar}
          activeStyle={activeStyle}
          fonts={fonts}
          onFormat={onFormat}
          markColor={markColor}
          onMark={onMark}
          fontColor={fontColor}
          onFontColor={onFontColor}
          onClose={onCloseMiniToolbar}
        />
      )}
    </div>
  );
}
