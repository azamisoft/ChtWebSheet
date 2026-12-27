// Sheets keep their logical column order, the scroll container is always LTR.
// Anchor the viewport to the first logical column across size/zoom changes.
import { coordinateToPixels, sheetColumnsRightToLeft } from "../editing/selection-and-cell-text.js";

const painted = new WeakMap();

export function columnBounds(sheet, first, last) {
  const a = coordinateToPixels(sheet, "col", first - 1);
  const b = coordinateToPixels(sheet, "col", last);
  return { left: Math.min(a, b), right: Math.max(a, b), width: Math.abs(b - a) };
}

export function columnViewportOffset(sheet, host) {
  if (!sheetColumnsRightToLeft(sheet)) return host.scrollLeft;
  const previous = painted.get(host);
  if (previous?.sheet !== sheet) return 0;
  const max = Math.max(0, previous.end - Math.max(previous.width, host.clientWidth));
  const offset = Math.max(0, max - host.scrollLeft);
  return (offset * (sheet.displayScale || 1)) / previous.scale;
}

export function prepareColumnViewport(sheet, host, override) {
  if (!host) return override;
  if (!sheetColumnsRightToLeft(sheet)) {
    const reset = painted.delete(host);
    return reset && !Number.isFinite(override?.scrollLeft) ? { ...override, scrollLeft: 0 } : override;
  }
  const end = coordinateToPixels(sheet, "col", 0);
  const width = host.clientWidth;
  const max = Math.max(0, end - width);
  const left = Number.isFinite(override?.scrollLeft)
    ? override.scrollLeft
    : max - columnViewportOffset(sheet, host);
  painted.set(host, { sheet, end, width, scale: sheet.displayScale || 1 });
  return { ...override, scrollLeft: Math.round(Math.min(max, Math.max(0, left))) };
}
