import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
} from "react";

import type { CellPos } from "@/lib/data/excel";
import type { ScrollPos, Size } from "@/lib/core/geometry";
import { indexAt } from "@/lib/core/gridMetrics";
import { SPLIT_BAR, SPLIT_BAR_SPACE, type PaneId } from "@/lib/core/gridSplit";
import type { GridMetrics, SplitState, ViewportRefs } from "@/hooks/grid/gridShared";

type SplitBarKey = "hLeft" | "hRight" | "vTop" | "vBottom";

export interface UseSplitBarsOptions {
  split: SplitState;
  /** The split's own cell, for dragging its line to another boundary. */
  splitCell?: CellPos | null;
  box: Size;
  zoom: number;
  metrics: GridMetrics;
  tabsShown: boolean;
  viewport: ViewportRefs;
  /** The element the tab row lays the horizontal bars out in. */
  splitBarHost?: HTMLElement | null;
  /** Reports where the vertical split line sits, for the tab row's bars. */
  onSplitLine?: (x: number | null) => void;
  onSplitChange?: (split: CellPos) => void;
  /** A pane's own scroll, for placing the line while it is dragged. */
  bandOffset: (pane: PaneId) => ScrollPos;
  colCount: number;
}

/**
 * The scrollbars a split window shows: two per axis, one per band, each a
 * native scrollbar in its own strip over the sheet — the scroller has only one
 * pair and a split needs two. With the sheet tabs on screen the horizontal
 * pair leaves the grid for the tab row, where Excel draws it.
 *
 * Also the line itself: the grip that moves a split to the column or row
 * boundary under the pointer, and the placement the tab row is told about.
 */
export function useSplitBars({
  split: { splitGeometry, splitBands, setSplitBands },
  splitCell: split,
  box,
  zoom,
  metrics: { headerW, headerH, cols, rows, displayRowCount, sheetRowOf },
  tabsShown,
  viewport: { viewportRef, zoomRef },
  splitBarHost = null,
  onSplitLine,
  onSplitChange,
  bandOffset,
  colCount,
}: UseSplitBarsOptions) {
  const splitBarRefs = useRef(new Map<SplitBarKey, HTMLDivElement>());
  /** The pixel each bar was last put at, clamped by the browser if need be. */
  const splitBarEcho = useRef(new Map<SplitBarKey, number>());
  const [splitDrag, setSplitDrag] = useState<"x" | "y" | null>(null);
  const [tabBarLayout, setTabBarLayout] = useState<{ width: number; left: number } | null>(null);

  /**
   * The bars Excel draws for a split: one under the left panes and one under
   * the right, one at the right of the top panes and one of the bottom. Each is
   * a native scrollbar in its own strip, over the sheet, because the scroller
   * has only one pair and a split needs two.
   *
   * With the sheet tabs on screen the horizontal pair is drawn in the tab row
   * instead — level with the tabs, where Excel has it — so only the vertical
   * bars belong to the grid then, and they may run all the way down.
   */
  const splitBars = useMemo(() => {
    if (!splitGeometry || !splitBands || box.width <= 0) return [];
    const z = zoom / 100;
    const hasX = splitGeometry.x > headerW;
    const hasY = splitGeometry.y > headerH;
    const contentW = (headerW + cols.total) * z;
    const contentH = (headerH + rows.total) * z;
    const splitX = splitGeometry.x + SPLIT_BAR;
    const splitY = splitGeometry.y + SPLIT_BAR;
    const bar = 16;
    const bottom = box.height - (tabsShown ? 0 : SPLIT_BAR_SPACE);
    const bars: {
      key: SplitBarKey;
      axis: "x" | "y";
      style: CSSProperties;
      content: number;
    }[] = [
      {
        key: "vTop",
        axis: "y",
        style: {
          top: 0,
          right: 0,
          height: Math.max(0, hasY ? splitGeometry.y : bottom),
          width: bar,
        },
        content: contentH,
      },
    ];
    if (!tabsShown) {
      bars.push({
        key: "hLeft",
        axis: "x",
        style: {
          left: 0,
          bottom: 0,
          width: Math.max(0, hasX ? splitGeometry.x : box.width),
          height: bar,
        },
        content: contentW,
      });
    }
    if (hasX && !tabsShown) {
      bars.push({
        key: "hRight",
        axis: "x",
        style: {
          left: splitX * z,
          bottom: 0,
          width: Math.max(0, box.width - splitX * z),
          height: bar,
        },
        content: contentW,
      });
    }
    if (hasY) {
      bars.push({
        key: "vBottom",
        axis: "y",
        style: {
          top: splitY * z,
          right: 0,
          height: Math.max(0, bottom - splitY * z),
          width: bar,
        },
        content: contentH,
      });
    }
    return bars;
  }, [splitGeometry, splitBands, box, zoom, headerW, headerH, cols.total, rows.total, tabsShown]);

  /** Puts each bar back on its band's position; an echo of our own write is ignored. */
  useEffect(() => {
    if (!splitBands) return;
    const z = zoom / 100;
    for (const [key, el] of splitBarRefs.current) {
      if (key === "hLeft" || key === "hRight") {
        const want = (key === "hLeft" ? splitBands.hLeft : splitBands.hRight) * z;
        if (Math.abs(el.scrollLeft - want) > 1) el.scrollLeft = want;
        // The engine may clamp to the bar's own reach; record what it took,
        // not what was asked for, so that echo is recognised as ours. Reading
        // back the *asked* value here made a band past the reach bounce: the
        // clamp wrote the band back, the next wheel moved it again, and the
        // content jittered up and down.
        splitBarEcho.current.set(key, el.scrollLeft);
      } else {
        const want = (key === "vTop" ? splitBands.vTop : splitBands.vBottom) * z;
        if (Math.abs(el.scrollTop - want) > 1) el.scrollTop = want;
        splitBarEcho.current.set(key, el.scrollTop);
      }
    }
  }, [splitBands, zoom]);

  const scrollSplitBar = (key: SplitBarKey) => (event: React.UIEvent<HTMLDivElement>) => {
    const z = zoom / 100;
    const el = event.currentTarget;
    const horizontal = key === "hLeft" || key === "hRight";
    const pixel = horizontal ? el.scrollLeft : el.scrollTop;
    const echo = splitBarEcho.current.get(key);
    if (echo !== undefined && Math.abs(pixel - echo) <= 1) return;
    const value = pixel / z;
    setSplitBands((prev) => {
      if (!prev) return prev;
      const current = prev[key];
      if (Math.abs(current - value) < 0.5) return prev;
      return { ...prev, [key]: value };
    });
  };

  /** A tab-row bar, sent back to the band it drives. */
  const scrollTabBand = useCallback(
    (band: "hLeft" | "hRight", value: number) => {
      setSplitBands((prev) => {
        if (!prev) return prev;
        if (Math.abs(prev[band] - value) < 0.5) return prev;
        return { ...prev, [band]: Math.max(0, value) };
      });
    },
    [setSplitBands],
  );

  /**
   * Where the vertical split line sits, for the tab row to break its bars at;
   * null when there is no line to speak of — a split across rows only, or one
   * whose line has been pinned to the header. Read in a layout effect, so the
   * tab row is laid out for it in the same frame.
   */
  useLayoutEffect(() => {
    onSplitLine?.(
      splitGeometry && splitGeometry.x > headerW ? splitGeometry.x * (zoom / 100) : null,
    );
  }, [splitGeometry, zoom, onSplitLine, headerW]);

  /**
   * Where the tab row's two horizontal bars go. It is measured off the row
   * rather than worked out here, because the tabs take a share of it that
   * nothing on this side knows: `left` is the part of that free area which
   * lies left of the split, so the left bar can end where the line is.
   *
   * Read after every render and on the host's own resize: the tabs moving the
   * bars' start is a change of position, not of size, which no observer of the
   * host would see.
   */
  const measureTabBars = useCallback(() => {
    const host = splitBarHost;
    if (!host || !splitGeometry) {
      setTabBarLayout(null);
      return;
    }
    const hostRect = host.getBoundingClientRect();
    // The fractional width, so the right bar's lane lands on the vertical
    // bar's own: a rounded clientWidth left it two pixels too wide.
    const width = hostRect.width;
    const gridRect = viewportRef.current?.getBoundingClientRect();
    const line =
      splitGeometry.x * zoomRef.current - (hostRect.left - (gridRect?.left ?? hostRect.left));
    const lane = SPLIT_BAR_SPACE + SPLIT_BAR;
    const left =
      splitGeometry.x > headerW
        ? Math.max(0, Math.min(width - lane, line))
        : // One column band only: one bar, from the tabs to the bar lane.
          Math.max(0, width - SPLIT_BAR_SPACE);
    setTabBarLayout((prev) =>
      prev && prev.width === width && Math.abs(prev.left - left) < 0.5 ? prev : { width, left },
    );
  }, [splitBarHost, splitGeometry, headerW, viewportRef, zoomRef]);

  useLayoutEffect(() => {
    measureTabBars();
  });

  useEffect(() => {
    const host = splitBarHost;
    if (!host) return;
    const observer = new ResizeObserver(measureTabBars);
    observer.observe(host);
    return () => observer.disconnect();
  }, [splitBarHost, measureTabBars]);

  /**
   * Dragging a split line moves it to the column or row boundary under the
   * pointer. The line is drawn in the top-left pane's coordinate space, so
   * that is the scroll its pixels address.
   */
  useEffect(() => {
    if (!splitDrag || !splitGeometry || !split) return;
    const onMove = (event: PointerEvent) => {
      const el = viewportRef.current;
      if (!el) return;
      const rect = el.getBoundingClientRect();
      const z = zoomRef.current;
      const anchor = bandOffset("tl");
      if (splitDrag === "x") {
        const left = anchor.left;
        const x = (event.clientX - rect.left) / z + left - headerW;
        const col = Math.max(1, Math.min(colCount - 1, indexAt(cols.offsets, x)));
        if (col !== split.col) onSplitChange?.({ row: split.row, col });
        return;
      }
      const top = anchor.top;
      const y = (event.clientY - rect.top) / z + top - headerH;
      const display = Math.max(1, Math.min(displayRowCount - 1, indexAt(rows.offsets, y)));
      const row = sheetRowOf(display);
      if (row > 0 && row !== split.row) {
        onSplitChange?.({ row, col: split.col });
      }
    };
    const onUp = () => setSplitDrag(null);
    window.addEventListener("pointermove", onMove);
    window.addEventListener("pointerup", onUp, { once: true });
    return () => {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onUp);
    };
  }, [
    splitDrag,
    splitGeometry,
    split,
    splitBands,
    bandOffset,
    onSplitChange,
    cols,
    rows,
    colCount,
    displayRowCount,
    sheetRowOf,
    headerW,
    headerH,
    viewportRef,
    zoomRef,
  ]);

  /**
   * The tab row's right bar starts at the split line, or at the tabs when the
   * line is behind them and there is no left bar to draw.
   */
  const tabBarRightLeft = tabBarLayout && tabBarLayout.left > 0 ? tabBarLayout.left + SPLIT_BAR : 0;

  /**
   * The left column band's visible width. Without a column split there is no
   * line, and the band is the whole sheet — which is also the width its bar has
   * to be measured against, or the bar's own share of the sheet comes out at
   * nothing.
   */
  const tabBarLeftPane =
    (splitGeometry && splitGeometry.x > headerW ? splitGeometry.x : box.width) * (zoom / 100);

  return {
    splitBars,
    splitBarRefs,
    scrollSplitBar,
    scrollTabBand,
    tabBarLayout,
    tabBarRightLeft,
    tabBarLeftPane,
    beginSplitDrag: (axis: "x" | "y") => setSplitDrag(axis),
  };
}
