import {
  Columns3,
  File,
  LayoutGrid,
  Maximize,
  Percent,
  Plus,
  Snowflake,
  SplitSquareHorizontal,
  SquareDashed,
  ZoomIn,
} from "lucide-react";
import { useTranslation } from "react-i18next";

import { Group, RibbonCheck, RibbonLarge, RibbonLargeMenu } from "@/components/app/RibbonParts";
import { DropdownMenuItem } from "@/components/ui/dropdown-menu";
import type { ViewMode } from "@/lib/core/viewMode";

const ZOOMS = [50, 75, 100, 125, 150, 200];

/** The View tab: workbook views, the Show switches, zoom and the window group. */
export function RibbonView({
  view,
  onView,
  showGrid,
  onToggleGridLines,
  showHeadings,
  onToggleHeadings,
  focusCell,
  onToggleFocusCell,
  sidebarOpen,
  onToggleSidebar,
  sheetTabsOpen,
  onToggleSheetTabs,
  zoom,
  onZoom,
  onZoomToSelection,
  frozen,
  onToggleFreeze,
  splitOn,
  onToggleSplit,
}: {
  /** Which of Excel's views the sheet is drawn in, and the switch for it. */
  view: ViewMode;
  onView: (view: ViewMode) => void;
  /**
   * Whether the sheet on screen shows Excel's gridlines and row/column
   * headings. View > Show and Page Layout > Sheet Options are the same two
   * switches, so both groups read and flip these.
   */
  showGrid: boolean;
  onToggleGridLines: () => void;
  showHeadings: boolean;
  onToggleHeadings: () => void;
  /** Whether the cursor's row and column are washed, and the switch for it. */
  focusCell: boolean;
  onToggleFocusCell: () => void;
  sidebarOpen: boolean;
  onToggleSidebar: () => void;
  sheetTabsOpen: boolean;
  onToggleSheetTabs: () => void;
  /** The grid's zoom, in percent. */
  zoom: number;
  onZoom: (zoom: number) => void;
  /** Fits the selection to the window, Excel's Zoom to Selection. */
  onZoomToSelection: () => void;
  /** Whether any frozen band is in force, the file's included. */
  frozen: boolean;
  onToggleFreeze: () => void;
  splitOn: boolean;
  onToggleSplit: () => void;
}) {
  const { t } = useTranslation();
  return (
    <>
      <Group label={t("ribbon.workbookViews")}>
        <RibbonLarge
          icon={<LayoutGrid />}
          label={t("ribbon.normalView")}
          pressed={view === "normal"}
          onClick={() => onView("normal")}
        />
        <RibbonLarge
          icon={<SquareDashed />}
          label={t("ribbon.pageBreakView")}
          pressed={view === "pageBreak"}
          onClick={() => onView("pageBreak")}
        />
        <RibbonLarge icon={<File />} label={t("ribbon.pageLayoutView")} disabled />
      </Group>
      <Group label={t("ribbon.show")}>
        <div className="grid grid-cols-2 gap-x-4 gap-y-1">
          <RibbonCheck label={t("ribbon.ruler")} />
          <RibbonCheck
            label={t("ribbon.headings")}
            checked={showHeadings}
            onClick={onToggleHeadings}
          />
          <RibbonCheck
            label={t("ribbon.gridlines")}
            checked={showGrid}
            onClick={onToggleGridLines}
          />
          <RibbonCheck
            label={t("ribbon.focusCellShort")}
            checked={focusCell}
            onClick={onToggleFocusCell}
          />
          <RibbonCheck label={t("ribbon.formulaBar")} checked />
          <RibbonCheck
            label={t("ribbon.sidebar")}
            checked={sidebarOpen}
            onClick={onToggleSidebar}
          />
          <RibbonCheck
            label={t("ribbon.sheetTabs")}
            checked={sheetTabsOpen}
            onClick={onToggleSheetTabs}
          />
        </div>
      </Group>
      <Group label={t("ribbon.zoomGroup")}>
        <RibbonLargeMenu
          icon={<ZoomIn />}
          label={t("ribbon.zoomGroup")}
          title={`${t("ribbon.zoomGroup")} ${Math.round(zoom)}%`}
          caret
        >
          {ZOOMS.map((value) => (
            <DropdownMenuItem key={value} className="text-xs" onSelect={() => onZoom(value)}>
              {value}%
            </DropdownMenuItem>
          ))}
        </RibbonLargeMenu>
        <RibbonLarge icon={<Percent />} label={t("ribbon.zoom100")} onClick={() => onZoom(100)} />
        <RibbonLarge
          icon={<Maximize />}
          label={t("ribbon.zoomToSelection")}
          onClick={onZoomToSelection}
        />
      </Group>
      <Group label={t("ribbon.window")}>
        <RibbonLarge
          icon={<Snowflake />}
          label={t("ribbon.freezePanes")}
          pressed={frozen}
          onClick={onToggleFreeze}
        />
        <RibbonLarge
          icon={<SplitSquareHorizontal />}
          label={t("ribbon.splitPanes")}
          pressed={splitOn}
          onClick={onToggleSplit}
        />
        <RibbonLarge icon={<Plus />} label={t("ribbon.newWindow")} disabled />
        <RibbonLarge icon={<LayoutGrid />} label={t("ribbon.arrangeAll")} disabled />
        <RibbonLarge icon={<Columns3 />} label={t("ribbon.viewSideBySide")} disabled />
      </Group>
    </>
  );
}
