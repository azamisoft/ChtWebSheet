// The grid and Excel both consume one effective hidden flag. Keep the
// individual causes on the row so a filter cannot undo a manual hide.
let version = 0;
export const visibilityVersion = () => version;
export function manualHidden(row) {
  return row.manualHidden ?? (!!row.hidden && !row.outlineHidden && !row.filterHidden);
}
function refresh(row, changedFilter = false) {
  const hidden = !!(row.manualHidden || row.outlineHidden || row.filterHidden);
  if (hidden !== !!row.hidden || changedFilter) version++;
  row.hidden = hidden;
}
export function setManualHidden(row, hidden) {
  row.manualHidden = !!hidden;
  refresh(row);
}
export function setFilterHidden(row, hidden) {
  if (!row) return;
  if (!row.hidden && !hidden && !row.filterHidden) return;
  row.manualHidden = manualHidden(row);
  const changed = !!row.filterHidden !== !!hidden;
  row.filterHidden = !!hidden;
  refresh(row, changed);
}
export function setOutlineHidden(row, hidden) {
  row.manualHidden = manualHidden(row);
  row.outlineHidden = !!hidden;
  refresh(row);
}

// Excel supplies only hidden=1. Reconcile legacy files against their actual
// filters once. Explicit manual flags (including overlap) take precedence.
export function unclassifiedHiddenRows(sheet) {
  return (sheet.rows || []).filter(
    (r) => r?.hidden && r.manualHidden == null && !r.filterHidden && !r.outlineHidden,
  );
}
export function finishFilterImport(rows) {
  for (const row of rows) if (row.filterHidden) setManualHidden(row, false);
}
