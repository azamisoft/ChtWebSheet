import { tableKey, transformTableReferences } from "../workbook/table-identity.js";
import { canWriteTableArea } from "../workbook/table-write-plan.js";

function intersects(a, b) {
  return a && b && a.left <= b.right && a.right >= b.left && a.top <= b.bottom && a.bottom >= b.top;
}
function contains(a, b) {
  return a.left <= b.left && a.right >= b.right && a.top <= b.top && a.bottom >= b.bottom;
}

// Plan before clearing the destination. The source may contain several
// complete tables or overlap its destination. Neither case can be inferred
// from the pasted header values after the fact.
export function planTableMove(from, to, range, target, special, fixed) {
  const moving = [];
  for (const t of from.tables || []) {
    if (!intersects(t.range, range)) continue;
    if (!contains(range, t.range)) {
      if (t.showHeaderRow !== false && range.top <= t.range.top) return false;
      continue;
    }
    if (t.queryId || t.pivotNative || t.pivotSource || fixed(t)) return false;
    moving.push(t);
  }
  if (!moving.length) return null;
  if (
    special?.transpose ||
    (special && !["all", "allUsingSourceTheme"].includes(special.mode)) ||
    target.bottom - target.top !== range.bottom - range.top ||
    target.right - target.left !== range.right - range.left ||
    (to.tables || []).some((t) => !moving.includes(t) && intersects(t.range, target)) ||
    !canWriteTableArea(from, range) ||
    !canWriteTableArea(to, target)
  )
    return false;
  const dx = target.left - range.left,
    dy = target.top - range.top;
  const translate = (r) => ({
    ...r,
    sheetIndex: target.sheetIndex,
    top: r.top + dy,
    bottom: r.bottom + dy,
    left: r.left + dx,
    right: r.right + dx,
  });
  const shiftMap = (map) =>
    Object.fromEntries(Object.entries(map || {}).map(([col, v]) => [Number(col) + dx, v]));
  const sort = (s) =>
    s?.range && {
      ...s,
      range: translate(s.range),
      keys: (s.keys || []).map((k) =>
        s.orientation === "columns" ? { ...k, row: k.row + dy } : { ...k, col: k.col + dx },
      ),
    };
  const filter = (f) =>
    f?.range && {
      ...f,
      range: translate(f.range),
      criteria: shiftMap(f.criteria),
      hiddenButtons: shiftMap(f.hiddenButtons),
      ...(f.sortState && { sortState: sort(f.sortState) }),
    };
  const owned = (state) => state?.range && moving.some((t) => contains(t.range, state.range));
  const sheetFilter = owned(from.autoFilter) ? filter(from.autoFilter) : null;
  const sheetSort = owned(from.sortState) ? sort(from.sortState) : null;
  const names = new Set(moving.flatMap((t) => [t.name, t.displayName].filter(Boolean).map(tableKey)));
  return {
    names,
    apply(label) {
      if (from !== to) {
        from.tables = from.tables.filter((t) => !moving.includes(t));
        (to.tables ??= []).push(...moving);
      }
      for (const t of moving) {
        t.range = translate(t.range);
        t.ref = label(t.range);
        if (t.autoFilterState?.range) t.autoFilterState = filter(t.autoFilterState);
        if (t.sortState?.range) t.sortState = sort(t.sortState);
      }
      for (const [key, value] of [
        ["autoFilter", sheetFilter],
        ["sortState", sheetSort],
      ]) {
        if (!value) continue;
        delete from[key];
        // An unrelated active filter on the destination stays active.
        if (!to[key]?.range) to[key] = value;
      }
    },
  };
}

export function rebindMovedTables(formula, move) {
  if (!move.tables?.size || move.from.sheetIndex === move.to.sheetIndex) return formula;
  // Structured references are workbook-scoped. Drop a redundant old sheet
  // qualifier only for a table that actually moved.
  return transformTableReferences(
    formula,
    (name, spec, qualifier) => {
      if (qualifier && tableKey(qualifier) === tableKey(move.sourceName) && move.tables.has(tableKey(name)))
        return name + spec;
    },
    true,
  );
}
