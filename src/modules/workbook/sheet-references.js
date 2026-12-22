import { mapObjectReferences } from "./object-references.js";
import { mapFormulaSheets } from "../formula/excel-references.js";
import { editIntent, planFormula } from "./edit-intent.js";
import { shiftConditionReferences } from "./excel-conditions.js";
import {
  bindPivotSource,
  resolvePivotSheet,
  dependentSheetIndexes,
  renameDependencies,
} from "./pivot-dependencies.js";
import { tableKey as key, transformTableReferences, uniqueTableIdentifier } from "./table-identity.js";

// Formulas have two namespaces. A sheet qualifier binds by sheet, whereas a
// structured reference can bind to a workbook table without any qualifier.
function referenceMapper(previous, sheets, tables, definitions) {
  const resolve = (names) => {
    if (!names.some((n) => sheets.has(key(n)))) return;
    const updated = names.map((n) => (sheets.has(key(n)) ? sheets.get(key(n)) : n));
    if (updated.every(Boolean)) return updated;
    if (names.length === 1) return null;
    // Shrink a 3-D range towards the surviving sheets, in its original order.
    const [start, end] = names.map((n) => previous.findIndex((s) => key(s.name) === key(n)));
    if (start < 0 || end < 0) return null;
    const kept = previous
      .slice(Math.min(start, end), Math.max(start, end) + 1)
      .filter((s) => sheets.get(key(s.name)) !== null);
    if (start > end) kept.reverse();
    return kept.length < 2 ? kept.map((s) => s.name) : [kept[0].name, kept.at(-1).name];
  };
  return (source) => {
    if (typeof source !== "string" || !source) return source;
    const bound = tables.size
      ? transformTableReferences(source, (name, spec, qualifier) => {
          if (!name) return;
          const binding = tables.get(key(name));
          if (!binding || (qualifier && key(qualifier) !== key(binding.owner))) return;
          return binding.name ? binding.name + spec : "#REF!";
        })
      : source;
    return mapFormulaSheets(bound, resolve, { sheets: previous, definedNames: definitions });
  };
}

function rewriteSheet(sheet, rewrite, names, touch) {
  const field = (target, property) => {
    const value = rewrite(target[property]);
    if (value === target[property]) return;
    touch();
    target[property] = value;
  };
  const validation = (target) => {
    const v = target.validation;
    if (!v) return;
    const formula = rewrite(v.formula);
    const formulae = v.formulae?.map(rewrite);
    if (formula === v.formula && !formulae?.some((f, i) => f !== v.formulae[i])) return;
    touch();
    target.validation = { ...v, formula, formulae };
  };
  for (const cell of Object.values(sheet.cells || {})) {
    if (cell.formula) {
      const next = rewrite(cell.formula);
      if (next !== cell.formula) {
        touch();
        planFormula(cell, next);
        cell.raw = cell.formula = next;
        cell.cached = null;
        cell.display = "";
      }
    }
    validation(cell);
    if (cell.hyperlink || cell.sparkline) mapObjectReferences(cell, rewrite, touch);
  }
  for (const detail of sheet.deferredDataValidations || []) validation(detail);
  for (const table of sheet.tables || [])
    for (const col of table.columns || []) {
      field(col, "calculatedColumnFormula");
      field(col, "totalsRowFormula");
    }
  if (sheet.excelConditions?.length) {
    // The XML and parsed form must change together. Work on an isolated
    // copy so history captures the unmodified conditional formats.
    const holder = { excelConditions: structuredClone(sheet.excelConditions) };
    if (shiftConditionReferences(holder, { targetSheetIndex: -1 }, 0, null, rewrite)) {
      touch();
      sheet.excelConditions = holder.excelConditions;
    }
  }
  for (const image of sheet.images || []) {
    mapObjectReferences(image, rewrite, touch);
    const { chart } = image;
    if (!chart) continue;
    for (const k of ["labelsRef", "titleRef", "sourceRef", "sourceRange"]) field(chart, k);
    if (chart.sourceSheet && names.has(key(chart.sourceSheet))) {
      touch();
      chart.sourceSheet = names.get(key(chart.sourceSheet)) || "#REF!";
    }
    for (const series of chart.series || []) {
      for (const k of ["nameRef", "valuesRef", "xValuesRef", "yValuesRef", "bubbleSizesRef"])
        field(series, k);
      for (const bar of series.errorBars || [])
        for (const key of ["plusRef", "minusRef"]) field(bar, key);
    }
  }
}

function bindTables(previous, targets, definitions) {
  const used = new Set(definitions.map((n) => key(n.name)));
  let nextId = 0;
  for (const tab of previous)
    for (const t of tab.tables || []) {
      if (t.name) used.add(key(t.name));
      if (t.displayName) used.add(key(t.displayName));
      nextId = Math.max(nextId, Number(t.id) || 0);
    }
  const bindings = new Map();
  for (const [source, copy] of targets) {
    for (const t of (copy || source).tables || []) {
      if (!t.range || t.pivotSource || t.pivotNative) continue;
      const name = copy ? uniqueTableIdentifier(t.name || t.displayName, used) : null;
      for (const alias of [t.name, t.displayName])
        if (alias) bindings.set(key(alias), { owner: source.name, name });
      if (copy) {
        t.name = t.displayName = name;
        if (t.id != null) t.id = ++nextId;
      }
    }
  }
  return bindings;
}

export function indexSheetTables(model) {
  model.sheets.forEach((sheet, sheetIndex) => {
    for (const t of sheet.tables || []) if (t.range) t.range.sheetIndex = sheetIndex;
  });
}

// Positions are serialization details. Resolve owners using the original
// objects before assigning positions, even when several tabs move at once.
export function changeSheetOrder(model, order, { copies = new Map(), rename, capture } = {}) {
  const previous = model.sheets;
  const positions = new Map(order.map((s, i) => [s, i]));
  const removed = previous.filter((s) => !positions.has(s));
  const targets = new Map(removed.map((s) => [s, null]));
  for (const [source, copy] of copies) targets.set(source, copy);
  const names = new Map([...targets].map(([s, to]) => [key(s.name), to?.name ?? null]));
  if (rename) names.set(key(rename.sheet.name), rename.name);
  const definitions = model.definedNames || [];
  const tables = targets.size ? bindTables(previous, targets, definitions) : new Map();
  const rewrite = referenceMapper(previous, names, tables, definitions);
  const affected = new Set();
  const sheetsBefore = [];
  const touch = (sheet) => {
    if (!capture || affected.has(sheet)) return;
    affected.add(sheet);
    sheetsBefore.push(...capture([previous.indexOf(sheet)]));
  };
  if (rename) for (const index of dependentSheetIndexes(model, rename.sheet)) touch(previous[index]);
  if (copies.size) {
    for (const [source, copy] of copies) {
      for (const [i, t] of (copy.tables || []).entries()) {
        if (!t.pivotSource) continue;
        const original = source.tables[i]?.pivotSource;
        const owner = original && resolvePivotSheet(model, original);
        if (copies.has(owner)) t.pivotSource = bindPivotSource(copies.get(owner), t.pivotSource);
      }
      rewriteSheet(copy, rewrite, names, () => {});
    }
  } else if (names.size) {
    for (const s of previous) if (positions.has(s)) rewriteSheet(s, rewrite, names, () => touch(s));
  }
  const definedNamesBefore = definitions.map((d) => ({ ...d }));
  const next = [];
  const bind = (d, owner, update) => {
    const n = { ...d };
    if (owner) n.sheetIndex = positions.get(owner);
    if (update) {
      const ref = rewrite(n.refersTo);
      if (ref !== n.refersTo) n[editIntent] = n.refersTo = ref;
    }
    next.push(n);
  };
  for (const d of definitions) {
    const owner = d.scope === "sheet" ? previous[d.sheetIndex] : null;
    if (owner && !positions.has(owner)) continue;
    bind(d, owner, !copies.size && names.size);
    if (copies.has(owner)) bind(d, copies.get(owner), true);
  }
  if (rename) renameDependencies(model, rename.sheet, rename.name);
  model.sheets = order;
  model.definedNames = next;
  indexSheetTables(model);
  return {
    definedNamesBefore,
    definedNamesAfter: next.map((d) => ({ ...d })),
    ...(affected.size
      ? { sheetsBefore, sheetsAfter: capture([...affected].map((s) => positions.get(s))) }
      : {}),
  };
}

export function insertSheetModels(model, index, added, sources = []) {
  const order = model.sheets.slice();
  order.splice(index, 0, ...added);
  return changeSheetOrder(model, order, { copies: new Map(sources.map((s, i) => [s, added[i]])) });
}

export function removeSheetModels(model, indexes, capture) {
  const deleted = new Set(indexes);
  return changeSheetOrder(
    model,
    model.sheets.filter((_, i) => !deleted.has(i)),
    { capture },
  );
}

export function moveSheetModel(model, from, to) {
  const order = model.sheets.slice();
  order.splice(to, 0, ...order.splice(from, 1));
  return changeSheetOrder(model, order);
}
