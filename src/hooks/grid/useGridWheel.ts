import { useEffect, type RefObject } from "react";

import { ZOOM_WHEEL_STEP, stepZoom } from "@/lib/ui/zoom";
import type { PaneId } from "@/lib/core/gridSplit";
import type { GridMetrics, SplitState, ViewportRefs } from "@/hooks/grid/gridShared";

export interface UseGridWheelOptions {
  viewport: ViewportRefs;
  /** The pane a point is over, for the split's own scroll. */
  paneAtRef: RefObject<(x: number, y: number) => PaneId>;
  /** Takes the zoom one wheel step further. */
  onZoom: (percent: number) => void;
  /** Where the split's lines sit, and the bands the wheel moves. */
  split: Pick<SplitState, "splitGeometry" | "setSplitBands">;
  /** The gutter the scroll gets before the cells start. */
  metrics: GridMetrics;
  /** The sheet's whole height and width, for the split's clamp. */
  rowsTotal: number;
  colsTotal: number;
  /** The layer the unfrozen shapes live in. */
  pageLayerRef: RefObject<HTMLDivElement | null>;
  /** One layer per split pane. */
  paneLayers: RefObject<Map<PaneId, HTMLDivElement>>;
  /** Whether the layout in state belongs to the sheet on screen. */
  layoutReady: boolean;
  /** How many shape layers there are, which the second listener follows. */
  paneCount: number;
}

/**
 * The wheel: ctrl+wheel zooms as it does in Excel, a split answers the wheel
 * itself for the pane under the pointer, and a shape — which takes the pointer
 * so it can be dragged — passes the wheel back to the scroller.
 *
 * The listeners are native rather than React's because they have to
 * `preventDefault`, or the webview zooms the whole page as well as the sheet
 * and a wheel over a shape scrolls something other than the grid.
 */
export function useGridWheel({
  viewport: { viewportRef, zoomRef },
  paneAtRef,
  onZoom,
  split: { splitGeometry, setSplitBands },
  metrics: { headerW, headerH },
  rowsTotal,
  colsTotal,
  pageLayerRef,
  paneLayers,
  layoutReady,
  paneCount,
}: UseGridWheelOptions) {
  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const onWheel = (event: WheelEvent) => {
      if (event.ctrlKey || event.metaKey) {
        event.preventDefault();
        const percent = Math.round(zoomRef.current * 100);
        onZoom(stepZoom(percent, event.deltaY < 0 ? 1 : -1, ZOOM_WHEEL_STEP));
        return;
      }
      // In a split the wheel is answered here for every pane: the scroller's
      // own bars are hidden and its position no longer stands for a pane.
      if (!splitGeometry) return;
      const pane = paneAtRef.current(event.clientX, event.clientY);
      event.preventDefault();
      const z = zoomRef.current;
      // Shift makes the wheel horizontal, and the webview may or may not have
      // already swapped the axes by the time the event arrives. If it has not,
      // the vertical amount is the horizontal one.
      const swap = event.shiftKey && event.deltaX === 0;
      const dx = (swap ? event.deltaY : event.deltaX) / z;
      const dy = (swap ? 0 : event.deltaY) / z;
      const hasX = splitGeometry.x > headerW;
      const hasY = splitGeometry.y > headerH;
      setSplitBands((prev) => {
        if (!prev) return prev;
        const bottom = pane === "bl" || pane === "br";
        const right = pane === "tr" || pane === "br";
        const vKey = hasY && bottom ? "vBottom" : "vTop";
        const hKey = hasX && right ? "hRight" : "hLeft";
        return {
          ...prev,
          [vKey]: Math.max(0, Math.min(rowsTotal, prev[vKey] + dy)),
          [hKey]: Math.max(0, Math.min(colsTotal, prev[hKey] + dx)),
        };
      });
    };
    el.addEventListener("wheel", onWheel, { passive: false });
    return () => el.removeEventListener("wheel", onWheel);
  }, [
    viewportRef,
    paneAtRef,
    zoomRef,
    onZoom,
    splitGeometry,
    setSplitBands,
    headerW,
    headerH,
    rowsTotal,
    colsTotal,
  ]);

  useEffect(() => {
    const layers = [pageLayerRef.current, ...paneLayers.current.values()].filter(
      (layer): layer is HTMLDivElement => layer !== null,
    );
    if (layers.length === 0) return;
    const onWheel = (event: WheelEvent) => {
      const el = viewportRef.current;
      if (!el) return;
      event.preventDefault();
      event.stopPropagation();
      const forward = () =>
        el.dispatchEvent(
          new WheelEvent("wheel", {
            deltaX: event.deltaX,
            deltaY: event.deltaY,
            deltaMode: event.deltaMode,
            ctrlKey: event.ctrlKey,
            shiftKey: event.shiftKey,
            altKey: event.altKey,
            metaKey: event.metaKey,
            clientX: event.clientX,
            clientY: event.clientY,
            bubbles: true,
            cancelable: true,
          }),
        );
      // A split's panes are not the scroller's own position, so the wheel goes
      // to the grid, which answers it for the pane under the pointer. Without
      // this, scrolling over a shape moved the scroller instead — and the
      // layers follow the scroller only when there is no split.
      if (event.ctrlKey || event.metaKey || splitGeometry) {
        forward();
        return;
      }
      // Shift makes the wheel horizontal, and the webview may or may not have
      // already swapped the axes by the time the event arrives — cancelling its
      // default action is the whole point of this listener, so whichever it did
      // has to be answered here the same way the split path above answers it.
      const swap = event.shiftKey && event.deltaX === 0;
      el.scrollBy({ left: swap ? event.deltaY : event.deltaX, top: swap ? 0 : event.deltaY });
    };
    for (const layer of layers) layer.addEventListener("wheel", onWheel, { passive: false });
    return () => {
      for (const layer of layers) layer.removeEventListener("wheel", onWheel);
    };
  }, [layoutReady, splitGeometry, paneCount, viewportRef, pageLayerRef, paneLayers]);
}
