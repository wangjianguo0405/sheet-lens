import { useEffect, useLayoutEffect, useRef, useState, type CSSProperties } from "react";

interface SheetTabSplitBarProps {
  band: "hLeft" | "hRight";
  style: CSSProperties;
  /** The band's offset, in sheet units. */
  value: number;
  zoom: number;
  /** The sheet's whole width, and the pane's visible width, in screen pixels. */
  reach: number;
  pane: number;
  onScroll: (band: "hLeft" | "hRight", value: number) => void;
}

/**
 * One of a split's horizontal bars, drawn level with the sheet tabs.
 *
 * The tab row is narrower than the pane such a bar drives — the tabs take the
 * rest of it — so this cannot be a 1:1 view of the band the way the bars inside
 * the grid are. Its content is scaled instead, which keeps the thumb the same
 * share of the sheet that the engine's own bar draws: what is on screen, in the
 * shorter strip.
 */
export function SheetTabSplitBar({
  band,
  style,
  value,
  zoom,
  reach,
  pane,
  onScroll,
}: SheetTabSplitBarProps) {
  const ref = useRef<HTMLDivElement>(null);
  /** The position this bar was last put at from its band: its event is an echo. */
  const echoed = useRef(-1);
  /** The empty content's width, and the bar's own, in pixels. */
  const [metrics, setMetrics] = useState({ content: 0, client: 0 });

  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const measure = () => {
      const client = el.clientWidth;
      const content = Math.max(client, Math.round((client * reach) / Math.max(1, pane)));
      setMetrics((prev) =>
        prev.content === content && prev.client === client ? prev : { content, client },
      );
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    return () => observer.disconnect();
  }, [reach, pane]);

  const barRange = Math.max(0, metrics.content - metrics.client);
  const bandRange = Math.max(0, reach - pane);

  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const want = bandRange > 0 ? ((value * zoom) / 100 / bandRange) * barRange : 0;
    if (Math.abs(el.scrollLeft - want) > 1) {
      el.scrollLeft = want;
      // What the engine took, not what was asked for, so a clamp is still
      // recognised as our own write.
      echoed.current = el.scrollLeft;
    }
  }, [value, zoom, barRange, bandRange]);

  return (
    <div
      ref={ref}
      onScroll={() => {
        const el = ref.current;
        if (!el) return;
        if (Math.abs(el.scrollLeft - echoed.current) <= 1) return;
        if (barRange <= 0 || bandRange <= 0) return;
        onScroll(band, ((el.scrollLeft / barRange) * bandRange) / (zoom / 100));
      }}
      className="absolute overflow-x-auto overflow-y-hidden"
      style={style}
    >
      <div style={{ width: metrics.content, height: 1 }} />
    </div>
  );
}
