import { useCallback, useEffect, useRef, useState } from "react";
import { invoke } from "@tauri-apps/api/core";
import { listen } from "@tauri-apps/api/event";
import { getCurrentWebview } from "@tauri-apps/api/webview";
import { openUrl } from "@tauri-apps/plugin-opener";
import { EllipsisVertical } from "lucide-react";
import { toast } from "sonner";
import { useTranslation } from "react-i18next";

import { CanvasGrid } from "@/components/grid/CanvasGrid";
import type { SheetView, SheetViews } from "@/lib/model/sheetView";
import type { CellPos, PageSetup, SheetHyperlink } from "@/lib/data/excel";
import type { Point } from "@/lib/core/geometry";
import { AppDialogs } from "@/components/dialogs/AppDialogs";
import type { SettingsSection } from "@/components/dialogs/SettingsDialog";
import { AppMenu } from "@/components/app/AppMenu";
import { FileTabs } from "@/components/app/FileTabs";
import { FileTree } from "@/components/sidebar/FileTree";
import { Hint } from "@/components/shared/Hint";
import { FormulaBar } from "@/components/app/FormulaBar";
import { Ribbon } from "@/components/app/Ribbon";
import { SearchPanel } from "@/components/app/SearchPanel";
import { SheetSidebar } from "@/components/sidebar/SheetSidebar";
import { SheetScrollBar } from "@/components/app/SheetScrollBar";
import { SheetTabs } from "@/components/app/SheetTabs";
import { StatusBar } from "@/components/app/StatusBar";
import { Toaster } from "@/components/ui/sonner";
import { Welcome } from "@/components/app/Welcome";
import { TooltipProvider } from "@/components/ui/tooltip";
import { ORIGIN, selectionRef, selectionSize } from "@/lib/model/selection";
import { usePanels } from "@/hooks/app/usePanels";
import { useSearchPanel } from "@/hooks/app/useSearchPanel";
import { useGridNavigation } from "@/hooks/app/useGridNavigation";
import { useAppUpdater } from "@/hooks/app/useAppUpdater";
import { useGridReports } from "@/hooks/app/useGridReports";
import { useSessionEdits } from "@/hooks/app/useSessionEdits";
import { DEFAULT_ZOOM } from "@/lib/ui/zoom";
import { readUpdatePreferences, storeUpdatePreferences } from "@/lib/ui/autoUpdate";
import type { ViewMode } from "@/lib/core/viewMode";
import { useUndo, type SessionSnapshot, type UndoTabState } from "@/hooks/app/useUndo";
import { useShortcuts } from "@/hooks/app/useShortcuts";
import { useSheets } from "@/hooks/app/useSheets";
import { looksLikeWorkbook, useWorkbooks, type WorkbookTabs } from "@/hooks/app/useWorkbooks";

export default function App() {
  const { t, i18n } = useTranslation();
  const {
    panels,
    togglePanel,
    focusCell,
    setFocusCell,
    treeShown,
    setTreeShown,
    sheetListWidth,
    treeWidth,
    searchWidth,
    sheetBarWidth,
    sheetBarRef,
    startPanelDrag,
    startSheetBarDrag,
  } = usePanels();
  const [updatePreferences, setUpdatePreferences] = useState(readUpdatePreferences);
  const updater = useAppUpdater(i18n.language, updatePreferences);
  const {
    searchOpen,
    setSearchOpen,
    searchSeed,
    setSearchSeed,
    searchFocus,
    setSearchFocus,
    searchFor,
    searchPanelRef,
  } = useSearchPanel();
  const [gotoOpen, setGotoOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [settingsSection, setSettingsSection] = useState<SettingsSection>("general");
  const openSettings = useCallback((section: SettingsSection) => {
    setSettingsSection(section);
    setSettingsOpen(true);
  }, []);
  const [error, setError] = useState<string | null>(null);
  /**
   * Where each sheet of each open workbook was left scrolled. It is the tabs
   * that own this — a clue about a workbook nobody has open is not worth
   * keeping — so `closeTab` drops the whole entry, the way the tab's cursors go
   * with it.
   */
  const views = useRef<SheetViews>(new Map());
  /**
   * How a closed tab tells the undo history to forget it. A ref because the
   * history is built on the workbooks' own `selectTab`, so the two are wired in
   * that order.
   */
  const forgetHistoryRef = useRef<(path: string) => void>(() => {});
  const {
    tabs,
    setTabs,
    activePath,
    setActivePath,
    active,
    activeSheet,
    recentFiles,
    missingFiles,
    openPaths,
    handleOpen,
    handleOpenRecent,
    handleForgetRecent,
    handleClearRecents,
    handleNewTab,
    rememberFolder,
    selectTab,
    handleReorderTabs,
    updateActive,
    closeTab,
    closeTabs,
    reloadTab,
    handleCloseWorkbook,
  } = useWorkbooks({ setError, views, forgetHistoryRef });
  const tabsState: WorkbookTabs = { active, activePath, setTabs, updateActive };
  /**
   * The grid puts its "colour the field's selection, else the cell" function
   * here, so the ribbon's button — which is not inside the grid — can call it.
   * Null while no grid is mounted.
   */
  const textColorVia = useRef<((color: string | null) => void) | null>(null);
  /**
   * The grid's scroller. The sheet's scrollbar is drawn in the tab row, so it
   * has to be given the one thing it is a view of.
   */
  const [viewport, setViewport] = useState<HTMLDivElement | null>(null);
  /**
   * The tab row's free area, when it is drawing a split's horizontal bars. The
   * grid portals them there so they sit level with the tabs, as Excel draws
   * them; with the tabs hidden it draws them itself and this stays null.
   */
  const [splitBarHost, setSplitBarHost] = useState<HTMLDivElement | null>(null);
  /** Where the split line lies, in pixels from the grid's left edge. */
  const [splitLineX, setSplitLineX] = useState<number | null>(null);
  /** View scale as a percentage, the way Excel names it. */
  const [zoom, setZoom] = useState(DEFAULT_ZOOM);
  /** Bumped when the ribbon asks the grid to fit the selection to the window. */
  const [zoomToSelection, setZoomToSelection] = useState(0);
  /**
   * Whether the sheet on screen shows its gridlines and its row and column
   * headings — Excel's View > Show switches, repeated on the Page Layout tab.
   * The grid seeds both from the file when a sheet arrives; these are what the
   * ribbon flips.
   */
  const [showGrid, setShowGrid] = useState(true);
  const [showHeadings, setShowHeadings] = useState(true);
  /** The page setup of the sheet on screen, for the Scale to Fit group. */
  const [pageSetup, setPageSetup] = useState<PageSetup | null>(null);
  /** Where a cell's right-click put the mini toolbar, or null when it is away. */
  const [miniToolbar, setMiniToolbar] = useState<Point | null>(null);
  const closeMiniToolbar = useCallback(() => setMiniToolbar(null), []);
  /** The note the sidebar is pointing at, to be shown in the sheet. */
  const [notePreview, setNotePreview] = useState<CellPos | null>(null);
  const handleNotePreview = useCallback((note: CellPos | null) => setNotePreview(note), []);
  /**
   * The same box, for a split's own horizontal bar to be drawn in: a split
   * across rows only has one column band, so its bar lives where the sheet's
   * ordinary one does and the splitter keeps working.
   */
  const setSheetBarHost = useCallback(
    (element: HTMLDivElement | null) => {
      sheetBarRef.current = element;
      setSplitBarHost(element);
    },
    [sheetBarRef],
  );
  /** The search panel's box, so Escape can tell whose key it was. */
  /**
   * Bumped when the cursor is placed somewhere the grid has to show, rather
   * than somewhere the user is walking to. Switching sheets is not that: the
   * grid puts the view back where each sheet was left, which is a position the
   * cursor does not get to overrule.
   */
  const [reveal, setReveal] = useState(0);
  /**
   * The folder last picked in the workbook's file tree: highlighted there, and
   * where the next open dialog starts.
   */
  const [pickedDir, setPickedDir] = useState<string | null>(null);
  const pickFolder = useCallback(
    (path: string) => {
      setPickedDir(path);
      rememberFolder(path);
    },
    [rememberFolder],
  );
  // The toolbar belongs to the cell it was opened on; a sheet or workbook
  // switch leaves it pointing at nothing.
  useEffect(() => setMiniToolbar(null), [active?.info.path, activeSheet]);

  const selection = active?.cursors[active.sheet] ?? ORIGIN;

  /** What the sheet on screen is drawn in: its own switch, or the default. */
  const view: ViewMode = active ? (active.views[active.sheet] ?? active.defaultView) : "normal";

  /** Whether the sheet on screen is split, which brings its own scrollbars. */
  const splitOn = Boolean(active?.splitAt[active.sheet]);

  /**
   * The tabs as they stand, for the undo history: it takes a step's snapshot
   * between renders, when the latest `tabs` a callback closed over may already
   * be a render old.
   */
  const tabsRef = useRef(tabs);
  tabsRef.current = tabs;

  /** What an undo step reads and writes on a tab; the tab's shape stays here. */
  const readUndoState = useCallback((path: string): UndoTabState | null => {
    const tab = tabsRef.current.find((one) => one.info.path === path);
    if (!tab) return null;
    return {
      marks: tab.marks,
      formats: tab.formats,
      textColors: tab.textColors,
      tabColors: tab.tabColors,
      sheetHidden: tab.sheetHidden,
    };
  }, []);

  const restoreUndoState = useCallback(
    (step: SessionSnapshot) => {
      setTabs((prev) =>
        prev.map((tab) =>
          tab.info.path === step.path
            ? {
                ...tab,
                sheet: step.sheet,
                marks: step.marks,
                formats: step.formats,
                textColors: step.textColors,
                tabColors: step.tabColors,
                sheetHidden: step.sheetHidden,
                // The grid re-seeds the sheet's sizes, hidden lines and shape
                // offsets from the view store on a revision bump; this is what
                // draws the snapshot rather than the state it replaced.
                revision: tab.revision + 1,
              }
            : tab,
        ),
      );
    },
    [setTabs],
  );

  const { recordEdit, undo, redo, forgetHistory, canUndo, canRedo } = useUndo({
    views,
    readTab: readUndoState,
    selectTab,
    restoreTab: restoreUndoState,
  });
  // From here on, a closed tab takes its undo steps with it.
  forgetHistoryRef.current = forgetHistory;

  /** A grid-side session edit, recorded against the sheet showing. */
  const recordGridEdit = useCallback(() => {
    if (!active) return;
    recordEdit(active.info.path, active.sheet);
  }, [active, recordEdit]);

  const {
    sheetSelection,
    shown,
    hiddenNames,
    unhideOpen,
    setUnhideOpen,
    unhideAt,
    setUnhideAt,
    handleSheetClick,
    handleHideSheet,
    applySheetHidden,
    handleUnhideSheets,
    handleSheetSelect,
    handleSheetStep,
    handleReorderSheets,
  } = useSheets({ tabs: tabsState, recordEdit });

  const {
    detail,
    setDetail,
    activeStyle,
    setActiveStyle,
    frozenBands,
    setFrozenBands,
    filterOn,
    setFilterOn,
    extent,
    setExtent,
    filtered,
    setFiltered,
  } = useGridReports();

  const {
    markColor,
    fontColor,
    setFontColor,
    applyMark,
    applyFormat,
    applyTextColor,
    applyTabColor,
    applySplit,
    toggleSplit,
    toggleFreeze,
    toggleFilter,
    applyOutline,
  } = useSessionEdits({
    active,
    activeSheet,
    extent,
    frozenBands,
    setFrozenBands,
    filterOn,
    setFilterOn,
    setError,
    setTabs,
    recordEdit,
  });

  const {
    handleSelect,
    handleView,
    handleJump,
    handleGo,
    handleGoTarget,
    handleNameBoxGo,
    handleExtent,
  } = useGridNavigation({
    tabs: tabsState,
    setReveal,
    viewport,
    setExtent,
  });

  /**
   * A hyperlink the reader clicked. A place inside the workbook goes where a
   * search hit or Go To goes; an outside address is handed to the system, the
   * way Excel opens it.
   */
  const handleHyperlink = useCallback(
    (link: SheetHyperlink) => {
      if (link.target.kind === "url") {
        void openUrl(link.target.url).catch(() => toast.error(t("toast.openFailed")));
        return;
      }
      const sheet = link.target.sheet ?? active?.sheet;
      if (!sheet || !active) return;
      const target = active.info.sheets.find((one) => one.name === sheet);
      // A hidden sheet has no tab to land on — Excel does not jump to one either.
      if (!target || target.hidden) return;
      handleGo(sheet, link.target.row, link.target.col);
    },
    [active, handleGo, t],
  );

  /**
   * Flips one of the sheet's display switches and files the choice under the
   * sheet, the way its zoom is kept: leaving it and coming back finds it as it
   * was left. The grid seeds both when a sheet arrives.
   */
  const applyDisplay = useCallback(
    (which: "showGrid" | "showHeadings", on: boolean) => {
      if (!active) return;
      const bySheet = views.current.get(active.info.path) ?? new Map<string, SheetView>();
      const z = zoom / 100;
      // A sheet nobody has scrolled yet has no view of its own; where the
      // viewport sits is what its view would say.
      const view = bySheet.get(active.sheet) ?? {
        top: viewport ? viewport.scrollTop / z : 0,
        left: viewport ? viewport.scrollLeft / z : 0,
      };
      bySheet.set(
        active.sheet,
        which === "showGrid" ? { ...view, showGrid: on } : { ...view, showHeadings: on },
      );
      views.current.set(active.info.path, bySheet);
    },
    [active, zoom, viewport],
  );

  const toggleGridLines = useCallback(() => {
    const next = !showGrid;
    setShowGrid(next);
    applyDisplay("showGrid", next);
  }, [showGrid, applyDisplay]);

  const toggleHeadings = useCallback(() => {
    const next = !showHeadings;
    setShowHeadings(next);
    applyDisplay("showHeadings", next);
  }, [showHeadings, applyDisplay]);

  useEffect(() => {
    let unlisten: (() => void) | undefined;
    let disposed = false;

    getCurrentWebview()
      .onDragDropEvent((event) => {
        if (event.payload.type !== "drop") return;
        const paths = event.payload.paths.filter(looksLikeWorkbook);
        if (paths.length) void openPaths(paths);
      })
      .then((fn) => {
        if (disposed) fn();
        else unlisten = fn;
      })
      .catch(() => {});

    return () => {
      disposed = true;
      unlisten?.();
    };
  }, [openPaths]);

  /**
   * A workbook the system handed over rather than the reader: the file behind
   * Explorer's "Open with", at startup or — forwarded by the single-instance
   * plugin — while this window is already up. A window opened from a tab is
   * handed its own file the same way, but only looks for it once.
   */
  useEffect(() => {
    let disposed = false;
    const stops: (() => void)[] = [];
    /**
     * A workbook handed to this window rather than opened from it: by a
     * launch, or by another window of the app that had a tab dragged in. The
     * listener is bound to this window's label, so a hand-over meant for
     * another window is not taken here as well.
     */
    const here = getCurrentWebview().label;
    const take = (event: string) => {
      listen<string>(
        event,
        (message) => {
          if (looksLikeWorkbook(message.payload)) void openPaths([message.payload]);
        },
        { target: here },
      )
        .then((stop) => {
          if (disposed) stop();
          else stops.push(stop);
        })
        .catch(() => {});
    };
    void invoke<string | null>("startup_file")
      .then((path) => {
        if (path && looksLikeWorkbook(path)) void openPaths([path]);
      })
      .catch(() => {});
    void invoke<string | null>("window_file")
      .then((path) => {
        if (path && looksLikeWorkbook(path)) void openPaths([path]);
      })
      .catch(() => {});
    take("open-file");
    take("move-file");
    return () => {
      disposed = true;
      for (const stop of stops) stop();
    };
  }, [openPaths]);

  useShortcuts({
    tabs,
    activePath,
    activeStyle,
    applyFormat,
    toggleFilter,
    handleOpen,
    closeTab,
    selectTab,
    reloadTab,
    undo,
    redo,
    toggleFileTree: () => setTreeShown((shown) => !shown),
    setGotoOpen,
    setSearchOpen,
    setSearchSeed,
    setSearchFocus,
    searchPanelRef,
  });

  return (
    // Nothing here is a tooltip you can hover into — they are one line of text
    // beside the control. Turning that off also lets the pointer walk straight
    // from one small icon to its neighbour: with it on, Radix holds the old
    // hint open and treats the pointer as still on its way to it, so the next
    // icon's hint never appears.
    <TooltipProvider disableHoverableContent>
      {/* Dragging anywhere — a block of cells, a gutter, the sheet list — must
          not smear a text selection across the chrome, so nothing is
          selectable by default and the few read-only strings opt back in. */}
      <div className="flex h-screen w-screen flex-col overflow-hidden bg-background text-foreground select-none">
        <div className="flex min-h-0 flex-1">
          {/* The reader's own folders, beside the workbook rather than on the
              start page only: switching to another checkout's document is a
              thing done while reading, not before it. The column runs from
              the top bar to the status bar — the file tabs begin to its
              right, so nothing crosses it. */}
          {active && activeSheet && treeShown && (
            <>
              <div
                className="flex min-h-0 shrink-0 flex-col border-r border-border bg-sidebar"
                style={{ width: treeWidth }}
              >
                <FileTree
                  currentPath={active.info.path}
                  onOpenFile={handleOpenRecent}
                  onSelectFolder={pickFolder}
                  selectedPath={pickedDir}
                  clickExpands
                />
              </div>
              <Hint label={t("app.dragToResize")}>
                <div
                  role="separator"
                  aria-orientation="vertical"
                  aria-label={t("app.resizeFileTree")}
                  onPointerDown={(event) => startPanelDrag("fileTree", event)}
                  className="w-1 shrink-0 cursor-col-resize transition-colors hover:bg-[#107C41]/40"
                />
              </Hint>
            </>
          )}

          {/* The tabs and everything under them share the column beside the
              tree. The ribbon crosses the sheet list and the grid as it always
              has; the start page has no workbook for any of it. */}
          <div className="flex min-w-0 flex-1 flex-col">
            <FileTabs
              leading={
                <AppMenu
                  onOpen={handleOpen}
                  hasWorkbook={active !== null}
                  recents={{
                    recentFiles,
                    missingFiles,
                    onOpenRecent: handleOpenRecent,
                    onForgetRecent: handleForgetRecent,
                    onClearRecents: handleClearRecents,
                  }}
                  onCloseWorkbook={handleCloseWorkbook}
                  panels={{
                    fileTreeOpen: treeShown,
                    onToggleFileTree: () => setTreeShown((shown) => !shown),
                    sidebarOpen: panels.list,
                    onToggleSidebar: () => togglePanel("list"),
                    sheetTabsOpen: panels.tabs,
                    onToggleSheetTabs: () => togglePanel("tabs"),
                  }}
                  onShowShortcuts={() => setShortcutsOpen(true)}
                />
              }
              tabs={tabs.map((tab) => ({
                path: tab.info.path,
                fileName: tab.info.fileName,
              }))}
              active={activePath}
              actions={{
                onSelect: selectTab,
                onClose: closeTab,
                onCloseMany: closeTabs,
                onReload: (path) => void reloadTab(path),
              }}
              onReorder={handleReorderTabs}
              atHome={activePath === null}
              onHome={() => setActivePath(null)}
              onNew={handleNewTab}
            />

            {active && activeSheet ? (
              <>
                <Ribbon
                  undo={{ canUndo, canRedo, onUndo: undo, onRedo: redo }}
                  styleControls={{
                    activeStyle,
                    onFormat: applyFormat,
                    markColor,
                    onMark: applyMark,
                    fontColor,
                    onFontColor: (color) => {
                      if (color !== null) setFontColor(color);
                      // The grid decides whether this lands on the whole selection
                      // or on the stretch of the open cell's text the reader selected.
                      textColorVia.current?.(color);
                    },
                  }}
                  switches={{
                    showGrid,
                    onToggleGridLines: toggleGridLines,
                    showHeadings,
                    onToggleHeadings: toggleHeadings,
                    focusCell,
                    onToggleFocusCell: () => setFocusCell((on) => !on),
                    sidebarOpen: panels.list,
                    onToggleSidebar: () => togglePanel("list"),
                    sheetTabsOpen: panels.tabs,
                    onToggleSheetTabs: () => togglePanel("tabs"),
                  }}
                  viewZoom={{ view, onView: handleView, zoom, onZoom: setZoom }}
                  frozen={frozenBands.rows > 0 || frozenBands.cols > 0}
                  onToggleFreeze={toggleFreeze}
                  splitOn={splitOn}
                  onToggleSplit={toggleSplit}
                  filterOn={filterOn}
                  onToggleFilter={() => void toggleFilter()}
                  onGroup={applyOutline}
                  onFind={() => setSearchOpen(true)}
                  onGoTo={() => setGotoOpen(true)}
                  onZoomToSelection={() => setZoomToSelection((n) => n + 1)}
                  pageSetup={pageSetup}
                  miniToolbar={miniToolbar}
                  onCloseMiniToolbar={closeMiniToolbar}
                />

                {error && (
                  <div className="flex shrink-0 items-center justify-between gap-2 border-b border-border bg-destructive/10 px-3 py-1 text-[11px] text-destructive">
                    <span className="truncate" title={error}>
                      {error}
                    </span>
                    <button
                      type="button"
                      className="shrink-0 underline"
                      onClick={() => setError(null)}
                    >
                      {t("app.dismiss")}
                    </button>
                  </div>
                )}

                <div className="flex min-h-0 flex-1">
                  {panels.list && (
                    <SheetSidebar
                      sheetListProps={{
                        path: active.info.path,
                        sheets: active.info.sheets,
                        hidden: new Set(hiddenNames),
                        active: active.sheet,
                        colors: active.tabColors,
                        onSelect: handleSheetSelect,
                        onColor: applyTabColor,
                        onHide: (name) => applySheetHidden(name, true),
                        onUnhide: (at) => {
                          setUnhideAt(at);
                          setUnhideOpen(true);
                        },
                      }}
                      width={sheetListWidth}
                      onGo={(row, col) => handleGo(active.sheet, row, col)}
                      onPreview={handleNotePreview}
                      onDrag={(event) => startPanelDrag("sheetList", event)}
                    />
                  )}

                  {/* The strip is at the foot of the sheet area, as Excel's is, so
                  it stops where the search panel begins rather than running
                  under it. */}
                  <div className="flex min-w-0 flex-1 flex-col">
                    <div className="min-h-0 flex-1">
                      <CanvasGrid
                        path={active.info.path}
                        sheet={activeSheet}
                        revision={active.revision}
                        views={views.current}
                        selection={selection}
                        marks={active.marks}
                        formats={active.formats}
                        textColors={active.textColors}
                        textColorVia={textColorVia}
                        onTextColor={applyTextColor}
                        onFormatColor={(color) => applyFormat({ color })}
                        onActiveStyle={setActiveStyle}
                        frozen={active.frozen[active.sheet] ?? null}
                        onFrozenChange={setFrozenBands}
                        filterPane={active.filterPane[active.sheet] ?? null}
                        onFilterState={setFilterOn}
                        sessionOutline={active.sessionOutline[active.sheet] ?? null}
                        split={active.splitAt[active.sheet] ?? null}
                        onSplitChange={applySplit}
                        onMiniToolbar={setMiniToolbar}
                        onPreviewNote={handleNotePreview}
                        onSearchValue={searchFor}
                        onSelect={handleSelect}
                        onHyperlink={handleHyperlink}
                        onEdit={recordGridEdit}
                        onDetail={setDetail}
                        onExtent={handleExtent}
                        onPageSetup={setPageSetup}
                        onFiltered={setFiltered}
                        onSheetStep={handleSheetStep}
                        reveal={reveal}
                        previewNote={notePreview}
                        zoom={zoom}
                        onZoom={setZoom}
                        zoomToSelection={zoomToSelection}
                        showGrid={showGrid}
                        onShowGrid={setShowGrid}
                        showHeadings={showHeadings}
                        onShowHeadings={setShowHeadings}
                        hideHScroll={panels.tabs || splitOn}
                        tabsShown={panels.tabs}
                        splitBarHost={panels.tabs && splitOn ? splitBarHost : null}
                        onSplitLine={setSplitLineX}
                        pageBreak={view === "pageBreak"}
                        focusCell={focusCell}
                        onViewport={setViewport}
                        bar={
                          <FormulaBar
                            reference={selectionRef(selection)}
                            value={detail?.text ?? ""}
                            onGo={handleNameBoxGo}
                          />
                        }
                      />
                    </div>
                    {panels.tabs && (
                      <SheetTabs
                        sheets={shown}
                        active={active.sheet}
                        selected={sheetSelection}
                        colors={active.tabColors}
                        hiddenCount={hiddenNames.length}
                        actions={{
                          onSelect: handleSheetSelect,
                          onTabClick: handleSheetClick,
                          onColor: applyTabColor,
                          onHide: handleHideSheet,
                          onUnhide: (at) => {
                            setUnhideAt(at);
                            setUnhideOpen(true);
                          },
                          onReorder: handleReorderSheets,
                        }}
                        splitX={splitOn ? splitLineX : null}
                        trailing={
                          // A split with two column bands draws its own pair here,
                          // segmented at the line. With one band — a split across
                          // rows only — the row stays exactly as it is: splitter,
                          // share and all. Only what drives the bar changes, from
                          // the view to the band, so choosing a row split does not
                          // move the scrollbar.
                          splitOn && splitLineX != null ? (
                            <div
                              ref={setSplitBarHost}
                              className="relative min-w-0 flex-1 self-stretch"
                            />
                          ) : (
                            <>
                              {/* Excel's splitter, at the left end of the sheet's
                            scrollbar: drag it and the scrollbar is longer or
                            shorter, the tabs taking what is left. Excel draws
                            it as a column of dots, so it can be found at all. */}
                              <Hint label={t("app.dragToResize")}>
                                <div
                                  role="separator"
                                  aria-orientation="vertical"
                                  aria-label={t("app.resizeSheetScrollBar")}
                                  onPointerDown={startSheetBarDrag}
                                  className="flex w-4 shrink-0 cursor-col-resize items-center justify-center text-muted-foreground/60 transition-colors hover:bg-[#107C41]/40 hover:text-foreground"
                                >
                                  <EllipsisVertical className="size-3" />
                                </div>
                              </Hint>
                              {/* A share of the row until it is dragged, so the length
                            is the row's rather than a number chosen here. The
                            bar is centred in the row; only the engine knows how
                            tall it is, so `SheetScrollBar` measures that. */}
                              <div
                                ref={setSheetBarHost}
                                className={`relative flex min-w-24 shrink items-center ${sheetBarWidth === null ? "w-1/3" : ""}`}
                                style={
                                  sheetBarWidth === null ? undefined : { width: sheetBarWidth }
                                }
                              >
                                {splitOn ? null : <SheetScrollBar viewport={viewport} />}
                              </div>
                            </>
                          )
                        }
                      />
                    )}
                  </div>

                  {searchOpen && (
                    <>
                      {/* Mirrors the sheet list's handle, on the other side. */}
                      <Hint label={t("app.dragToResize")}>
                        <div
                          role="separator"
                          aria-orientation="vertical"
                          aria-label={t("app.resizeSearch")}
                          onPointerDown={(event) => startPanelDrag("search", event)}
                          className="w-1 shrink-0 cursor-col-resize transition-colors hover:bg-[#107C41]/40"
                        />
                      </Hint>
                      <div ref={searchPanelRef} className="shrink-0" style={{ width: searchWidth }}>
                        <SearchPanel
                          path={active.info.path}
                          sheet={active.sheet}
                          seed={searchSeed}
                          focusSignal={searchFocus}
                          onJump={handleJump}
                          onClose={() => {
                            setSearchOpen(false);
                            setSearchSeed(null);
                          }}
                        />
                      </div>
                    </>
                  )}
                </div>
              </>
            ) : active ? (
              <div className="flex min-h-0 flex-1 items-center justify-center">
                <p className="text-xs text-muted-foreground">{t("app.noSheets")}</p>
              </div>
            ) : null}

            {/* The start page stays mounted behind a workbook, only hidden, so
                its loaded rows, scroll, selection and browsed folder come back
                as they were left instead of being read again from scratch. */}
            <div className={active ? "hidden" : "min-h-0 flex-1"}>
              <Welcome
                hidden={active !== null}
                onOpen={handleOpen}
                onForgetFile={handleForgetRecent}
                recentFiles={recentFiles}
                missingFiles={missingFiles}
                onOpenPaths={(paths) => void openPaths(paths)}
                onFolderPicked={rememberFolder}
                error={error}
                sidebarWidth={treeWidth}
                onStartSidebarResize={(event) => startPanelDrag("fileTree", event)}
                onOpenSettings={() => openSettings("general")}
                onOpenUpdates={() => openSettings("changelog")}
                updateAvailable={updater.updateAvailable}
              />
            </div>
          </div>
        </div>

        <StatusBar
          fileName={active?.info.fileName ?? null}
          sheetCount={active?.info.sheets.length ?? null}
          sheet={active?.sheet ?? null}
          size={extent ? t("app.extent", { rows: extent.rows, cols: extent.cols }) : null}
          span={activeSheet ? selectionSize(selection) : null}
          filtered={active ? filtered : null}
          viewZoom={{ view, onView: handleView, zoom, onZoom: setZoom }}
        />

        <AppDialogs
          gotoDialog={{
            open: gotoOpen,
            onOpenChange: setGotoOpen,
            sheets: shown.map((sheet) => sheet.name),
            currentSheet: active?.sheet ?? "",
            onGo: handleGoTarget,
          }}
          unhideDialog={{
            open: unhideOpen,
            onOpenChange: setUnhideOpen,
            sheets: hiddenNames,
            at: unhideAt,
            onUnhide: handleUnhideSheets,
          }}
          settingsDialog={{
            open: settingsOpen,
            onOpenChange: setSettingsOpen,
            initialSection: settingsSection,
            updater,
            updatePreferences,
            onChangeUpdatePreferences: (next) => setUpdatePreferences(storeUpdatePreferences(next)),
          }}
          shortcutsDialog={{ open: shortcutsOpen, onOpenChange: setShortcutsOpen }}
        />

        <Toaster />
      </div>
    </TooltipProvider>
  );
}
