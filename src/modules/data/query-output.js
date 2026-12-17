import { assertWritable } from "../workbook/write-policy.js";

const intersects = (a, b) =>
  a && b && a.left <= b.right && a.right >= b.left && a.top <= b.bottom && a.bottom >= b.top;
const same = (a, b) => intersects(a, b) && ["top", "left", "bottom", "right"].every((k) => a[k] === b[k]);

// An output owns only its last committed rectangle, never the union of
// old and new bounds. A legacy workbook may have no persisted binding.
export function planQueryOutput(sheet, target, query) {
  const previous = query?.range;
  const old = previous && previous.top === target.top && previous.left === target.left ? previous : null;
  const tables = sheet.tables || [];
  const owner =
    old &&
    tables.find(
      (t) =>
        same(t.range, old) &&
        (!t.queryId || t.queryId === query.id) &&
        (!query.outputTableId || query.outputTableId === t.id),
    );
  const overlaps = (r) => intersects(target, r) || intersects(old, r);
  for (const r of [target, old].filter(Boolean)) {
    if (
      !["top", "left", "bottom", "right"].every((k) => Number.isInteger(r[k])) ||
      r.top < 1 ||
      r.left < 1 ||
      r.bottom < r.top ||
      r.right < r.left ||
      r.bottom > 1048576 ||
      r.right > 16384
    )
      throw Error("クエリの出力範囲が無効です。");
    assertWritable(sheet, r);
  }
  if (
    tables.some((t) => t !== owner && overlaps(t.range)) ||
    sheet.queries?.some((q) => q !== query && q.loadMode !== "connectionOnly" && overlaps(q.range)) ||
    sheet.merges?.some(overlaps)
  )
    throw Error("クエリの更新先に別のテーブル、クエリまたは結合セルがあります。");
  return { target, old, owner };
}

// Clear only the two disjoint strips abandoned on a vertical or horizontal shrink.
export function clearQueryTail({ old, target }, clear) {
  if (!old) return;
  for (let row = old.top; row <= old.bottom; row++) {
    for (let col = row > target.bottom ? old.left : target.right + 1; col <= old.right; col++)
      clear(row, col);
  }
}
