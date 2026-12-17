import { updateCellModel } from "../editing/pointers-and-formula-evaluation.js";
import { child, xml, serialize } from "./excel-xml.js";
import { initialLayout } from "./pivot-layout.js";

// Native parts keep the names used at import. Resolve them against the live
// sheet at export without modifying the snapshot used by Undo.
export function sheetBinding(sheet) {
  return (sheet.pivotIdentity ??= { id: crypto.randomUUID(), originalName: sheet.name });
}
export function resolvePivotSheet(model, spec) {
  if (spec.sheetId) return model.sheets.find((s) => s.pivotIdentity?.id === spec.sheetId);
  return model.sheets.find((s) => s.name === spec.sheet);
}
export function tableDataRange(table) {
  const r = table.range;
  return {
    top: r.top,
    left: r.left,
    right: r.right,
    bottom: r.bottom - Number(table.showTotalsRow === true),
  };
}
export function livePivotRange(source, spec) {
  if (!spec.sourceTable) return spec.range;
  const t = source?.tables?.find(
    (t) => !t.pivotSource && (t.name === spec.sourceTable || t.displayName === spec.sourceTable),
  );
  return t?.range ? tableDataRange(t) : null;
}
export function bindPivotSource(sheet, spec) {
  const table = sheet.tables?.find(
    (t) =>
      !t.pivotSource &&
      t.range &&
      t.showHeaderRow !== false &&
      Object.entries(tableDataRange(t)).every(([k, n]) => n === spec.range[k]),
  );
  const sourceTable = table?.name || table?.displayName;
  return {
    ...spec,
    ...(sourceTable ? { sourceTable } : {}),
    sheet: sheet.name,
    sheetId: sheetBinding(sheet).id,
  };
}

export function dependentSheetIndexes(model, source) {
  return model.sheets.flatMap((sheet, index) => {
    if (sheet === source) return [index];
    const related = sheet.tables?.some(
      ({ pivotSource: spec }) =>
        spec &&
        (resolvePivotSheet(model, spec) === source ||
          [...Object.values(spec.slicerViews || {}), ...Object.values(spec.timelineViews || {})].some(
            (views) => views.some((v) => v.sheet === source.name),
          )),
    );
    return related ? [index] : [];
  });
}

export function renameDependencies(model, source, name) {
  const binding = sheetBinding(source);
  for (const sheet of model.sheets) {
    for (const table of sheet.tables || []) {
      const spec = table.pivotSource;
      if (!spec) continue;
      if (resolvePivotSheet(model, spec) === source) {
        spec.sheet = name;
        spec.sheetId = binding.id;
      }
      for (const views of [
        ...Object.values(spec.slicerViews || {}),
        ...Object.values(spec.timelineViews || {}),
      ])
        for (const view of views) if (view.sheet === source.name) view.sheet = name;
    }
  }
  source.name = name;
}

// A duplicate must never take ownership of the original sheet's native
// relationships, even when inserted before the original in tab order.
export function detachCopiedSheet(copy, source) {
  // Excel requires a unique VBA code name. Never bind a copy to the original module.
  if (copy.excelMetadata) delete copy.excelMetadata.codeName;
  delete copy.pivotIdentity;
  delete copy.excelSlicerAnchors;
  for (const table of copy.tables || []) {
    if (table.tableSlicers)
      table.tableSlicers = table.tableSlicers.map(({ cachePath, ...binding }) => binding);
    if (!table.pivotSource) continue;
    delete table.pivotNative;
    const spec = table.pivotSource;
    delete spec.slicerViews;
    delete spec.timelineViews;
    if (spec.sheet === source.name) table.pivotSource = bindPivotSource(copy, spec);
  }
}

export function rebindNativeOwners(model, saved) {
  if (!saved) return saved;
  const moved = new Map();
  for (const sheet of model.sheets) {
    const original = sheet.pivotIdentity?.originalName;
    if (original && original !== sheet.name) moved.set(original, sheet.name);
  }
  if (!moved.size) return saved;
  return {
    ...saved,
    owners: saved.owners.map((o) => (moved.has(o.name) ? { ...o, name: moved.get(o.name) } : o)),
    parts: saved.parts.map((part) => {
      if (!part.path.includes("pivotCacheDefinition")) return part;
      const doc = xml(part.source);
      const src = child(child(doc, "cacheSource"), "worksheetSource");
      const current = moved.get(src?.getAttribute("sheet"));
      if (!current) return part;
      src.setAttribute("sheet", current);
      return { ...part, source: serialize(doc) };
    }),
  };
}

export function checkReportDestination(table, range) {
  if (!table.pivotSource) return;
  const old = table.range;
  if (
    !range ||
    range.bottom - range.top !== old.bottom - old.top ||
    range.right - range.left !== old.right - old.left
  )
    removedDependency();
  if (table.pivotNative && (range.top !== old.top || range.left !== old.left))
    table.pivotLayout ??= initialLayout(table.pivotSource);
}

function removedDependency() {
  const lang = document.documentElement.lang;
  throw Error(
    lang.startsWith("zh")
      ? "该操作会删除透视表或切片器使用的字段。请先移除关联。"
      : lang.startsWith("en")
        ? "Remove the dependent pivot or slicer field before deleting its source."
        : "ピボットテーブルまたはスライサーで使用中のフィールドです。先に関連付けを解除してください。",
  );
}

function remapLayout(layout, field) {
  const next = structuredClone(layout);
  for (const key of ["rows", "columns", "slicers"]) next[key] = layout[key].map(field);
  for (const v of next.values) {
    v.field = field(v.field);
    if (v.base != null) v.base = field(v.base);
    for (const t of v.calc || []) if (typeof t === "object") t.ref = field(t.ref);
  }
  for (const it of next.items || []) it.field = field(it.field);
  for (const key of ["filters", "timelines", "groups", "subtotals", "slicerStyles"]) {
    if (layout[key])
      next[key] = Object.fromEntries(Object.entries(layout[key]).map(([k, v]) => [field(Number(k)), v]));
  }
  next.selections = Object.fromEntries(
    Object.entries(layout.selections).map(([key, v]) => [field(Number(key)), v]),
  );
  return next;
}

// Excel cannot refresh a rectangular source with an unnamed column. Only
// initialize new, empty header cells inside the original source rectangle.
function nameInsertedFields(sheet, range, start, amount) {
  const names = new Set();
  for (let col = range.left; col <= range.right; col++) {
    names.add(String(sheet.cells[range.top + ":" + col]?.raw ?? "").toLowerCase());
  }
  for (let col = start; col < start + amount; col++) {
    const cell = sheet.cells[range.top + ":" + col];
    if (cell?.formula || (cell?.raw != null && cell.raw !== "")) continue;
    let suffix = col - range.left + 1;
    while (names.has("column" + suffix)) suffix++;
    names.add("column" + suffix);
    updateCellModel(sheet, range.top, col, "Column" + suffix, { literal: true });
  }
}

// Shift each field from its old absolute column to its new relative index.
// Never assign a removed dependency to whichever column took its place.
export function shiftPivotSources(model, ctx, shiftRange, shiftIndex) {
  const { targetSheetIndex, axis, start, amount, action } = ctx;
  const source = model.sheets[targetSheetIndex];
  let changed = false;
  for (const sheet of model.sheets)
    for (const table of sheet.tables || []) {
      const spec = table.pivotSource;
      if (!spec || resolvePivotSheet(model, spec) !== source) continue;
      const old = spec.range;
      const next = shiftRange(old, start, amount, action);
      if (
        !next ||
        next.bottom <= next.top ||
        (axis === "row" && action === "delete" && start <= old.top && start + amount > old.top)
      )
        removedDependency();
      if (["top", "bottom", "left", "right"].every((k) => old[k] === next[k])) continue;
      const layout = table.pivotLayout || initialLayout(spec);
      if (axis === "col") {
        const field = (i) => {
          const col = shiftIndex(old.left + i, start, amount, action);
          if (col == null) removedDependency();
          return col - next.left;
        };
        table.pivotLayout = remapLayout(layout, field);
        if (action === "insert" && start > old.left && start <= old.right)
          nameInsertedFields(source, next, start, amount);
        for (const key of ["slicerViews", "timelineViews"])
          if (spec[key]) {
            const previous = spec[key];
            const views = {};
            for (const [key, controls] of Object.entries(previous)) {
              const col = shiftIndex(old.left + Number(key), start, amount, action);
              if (col != null) views[col - next.left] = controls;
            }
            spec[key] = views;
          }
        spec.valueIndex = table.pivotLayout.values.find((v) => v.op === "SUM")?.field ?? -1;
      } else table.pivotLayout = layout;
      if (spec.layout) spec.layout = structuredClone(table.pivotLayout);
      spec.range = next;
      changed = true;
    }
  return changed;
}

export function tableControl(table, field, attributes = {}) {
  const id = table.columns?.[field]?.id;
  return { ...attributes, field, ...(id != null ? { columnId: String(id) } : {}) };
}
export function rebindTableControls(table, nextTable) {
  if (!table.tableSlicers?.length) return;
  if (!nextTable) removedDependency();
  nextTable.tableSlicers = table.tableSlicers.map((control) => {
    const key = control.columnId ?? table.columns?.[control.field]?.id;
    const field = nextTable.columns?.findIndex((c) => key != null && String(c.id) === String(key)) ?? -1;
    if (field < 0) removedDependency();
    return tableControl(nextTable, field, control);
  });
}
