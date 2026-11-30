/**
 * Excel's zoom range and step sizes: the status bar's buttons move 10% a
 * click, Ctrl+wheel 15% a notch, and the slider is continuous between 10% and
 * 400%, so any percentage it lands on is a percentage Excel would accept.
 */
export const MIN_ZOOM = 10;
export const MAX_ZOOM = 400;
export const DEFAULT_ZOOM = 100;

/** One click of the status bar's zoom buttons. */
export const ZOOM_BUTTON_STEP = 10;
/** One notch of Ctrl+wheel. */
export const ZOOM_WHEEL_STEP = 15;

/** `step` percent up (`direction > 0`) or down, staying inside the range. */
export function stepZoom(percent: number, direction: number, step: number): number {
  return Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, Math.round(percent) + direction * step));
}
