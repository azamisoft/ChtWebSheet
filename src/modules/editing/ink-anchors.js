// A stroke moves with its leading cell, but never stretches with the grid.
// Keep pixel points for backwards compatibility. The anchor, not the last
// rendered position, determines location even while rows are collapsed.
import { coordinateToPixels, sheetColumnsRightToLeft } from "./selection-and-cell-text.js";

export function copyInkAnchor(anchor) {
  if (!anchor) return;
  const { row, col, dx, dy } = anchor;
  if (
    !Number.isInteger(row) ||
    row < 1 ||
    row > 1048576 ||
    !Number.isInteger(col) ||
    col < 1 ||
    col > 16384 ||
    !Number.isFinite(dx) ||
    !Number.isFinite(dy)
  )
    return;
  return { row, col, dx, dy };
}

function trackAt(sheet, axis, distance) {
  const col = axis === "col";
  const items = col ? sheet.columns : sheet.rows;
  const fallback = col ? sheet.defaultColumnWidth : sheet.defaultRowHeight;
  // Use half-open intervals. A point on a grid line belongs to the next
  // visible cell, including when several hidden tracks share that line.
  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    if (item?.hidden) continue;
    const size = (col ? item?.width : item?.height) || fallback || 0;
    if (distance < size - 0.005) return i + 1;
    distance -= size;
  }
  return Math.max(1, items.length);
}

export function positionedInk(sheet, strokes = sheet?.inkStrokes) {
  if (!strokes?.length) return [];
  const sign = sheetColumnsRightToLeft(sheet) ? -1 : 1;
  const rows = new Map(),
    cols = new Map();
  function edge(axis, index) {
    const cache = axis === "col" ? cols : rows;
    if (!cache.has(index)) cache.set(index, coordinateToPixels(sheet, axis, index - 1));
    return cache.get(index);
  }
  return strokes.map((stroke) => {
    if (!stroke?.points?.length) return stroke;
    let x = Infinity,
      y = Infinity;
    for (const p of stroke.points) {
      x = Math.min(x, sign * p.x);
      y = Math.min(y, p.y);
    }
    const anchor = copyInkAnchor(stroke.cellAnchor);
    if (!anchor) {
      const col = trackAt(sheet, "col", x - sign * edge("col", 1));
      const row = trackAt(sheet, "row", y - edge("row", 1));
      return {
        ...stroke,
        cellAnchor: { row, col, dx: x - sign * edge("col", col), dy: y - edge("row", row) },
      };
    }
    const dx = edge("col", anchor.col) + sign * (anchor.dx - x);
    const dy = edge("row", anchor.row) + anchor.dy - y;
    if (Math.abs(dx) < 1e-7 && Math.abs(dy) < 1e-7) return stroke;
    const points = stroke.points.map((p) => ({ ...p, x: p.x + dx, y: p.y + dy }));
    return { ...stroke, points };
  });
}

// Run before the structural edit, so even a legacy pixel-only stroke can
// resolve its cell against the original grid. Pin deleted anchors to the cut.
export function shiftInkAnchors(sheet, axis, start, delta) {
  if (!sheet.inkStrokes?.length || !delta) return;
  sheet.inkStrokes = positionedInk(sheet).map((stroke) => {
    const anchor = stroke?.cellAnchor;
    if (!anchor || anchor[axis] < start) return stroke;
    const index = anchor[axis] + delta;
    const next = { ...anchor, [axis]: Math.max(start, index) };
    if (index < start) next[axis === "col" ? "dx" : "dy"] = 0;
    return { ...stroke, cellAnchor: next };
  });
}
