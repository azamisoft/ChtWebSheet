import { matrixFormula } from "./array-context.js";
import { engineLiteral } from "../workbook/cell-content.js";
import { errorCode } from "./excel-values.js";
import { setSpillDependencies, settleReferences } from "./calculation-state.js";
// The formula engine can determine the dimensions of SEQUENCE statically.
// For functions whose extent depends on values, retain the matrix produced
// by the same evaluation as the anchor, including volatile results.
const matrices = new WeakMap();
const pending = new WeakMap();
const injected = new WeakMap();
const synchronizing = new WeakSet();
export const dynamicCall = /^=\s*(?:_xlfn\.)?(?:REGEXEXTRACT|TRIMRANGE|GROUPBY|PIVOTBY|RANDARRAY)\s*\(/i;
export function beforeArrayEdit(sheet, row, col, source) {
  const key = row + ":" + col;
  matrices.get(sheet)?.delete(key);
  pending.set(sheet, { key, source });
}
export function afterArrayEdit(sheet) {
  pending.delete(sheet);
}
// Share the live spill extents between permission checks and copy. A
// blocked formula has no followers, and stale entries cannot own cells.
export function* intersectingSpills(sheet, range) {
  if (!range) return;
  for (const [key, entry] of matrices.get(sheet) || []) {
    if (entry.blocked || entry.source !== sheet.cells[key]?.formula) continue;
    const { top, left, data } = entry;
    if (range.bottom < top || range.right < left ||
        range.top >= top + data.length || range.left >= left + data[0].length) continue;
    yield entry;
  }
}

export function splitsSpill(sheet, range) {
  for (const {top, left} of intersectingSpills(sheet, range)) {
    if (top < range.top || left < range.left) return true;
  }
  return false;
}

export function arrayCell(sheet, row, col) {
  const cache = matrices.get(sheet);
  if (!cache) return null;
  for (const [key, entry] of cache) {
    if (entry.blocked) continue;
    if (entry.source !== sheet.cells[key]?.formula) continue;
    const i = row - entry.top,
      j = col - entry.left;
    if (i >= 0 && j >= 0 && (i || j) && i < entry.data.length && j < entry.data[i].length) return entry;
  }
  return null;
}
export function spillFor(sheet, row, col, formula) {
  const entry = matrices.get(sheet)?.get(row + ":" + col);
  if (!entry || entry.blocked || entry.source !== formula) return null;
  return entry.data;
}
export function activeSpill(sheet, address) {
  const id = address.row + 1 + ":" + (address.col + 1);
  const entry = matrices.get(sheet)?.get(id);
  if (!entry || entry.blocked) return null;
  const edit = pending.get(sheet);
  return entry.source === (edit?.key === id ? edit.source : sheet.cells[id]?.formula) ? entry.data : null;
}
export function hasArrayResults(sheet) {
  return Boolean(matrices.get(sheet)?.size);
}
export function clearSheetArrays(sheet) {
  matrices.delete(sheet);
}
export function arrayTarget(sheet, address, name) {
  if (!sheet) return null;
  const key = address.row + 1 + ":" + (address.col + 1);
  const edit = pending.get(sheet);
  const source = edit?.key === key ? edit.source : sheet.cells?.[key]?.formula;
  if (!source) return null;
  if (name !== "CWSMATRIX") {
    if (!new RegExp("^=\\s*(?:_xlfn\\.)?" + name + "\\s*\\(", "i").test(source)) return null;
    // Exclude compound expressions such as REGEXEXTRACT(...,2)&"-suffix".
    let depth = 0,
      quote = "";
    for (let i = source.indexOf("("); i < source.length; i++) {
      const c = source[i];
      if (quote) {
        if (c === quote) quote = "";
        continue;
      }
      if (c === '"' || c === "'") quote = c;
      if (c === "(") depth++;
      if (c === ")" && --depth === 0 && source.slice(i + 1).trim()) return null;
    }
  }
  if (!matrices.has(sheet)) matrices.set(sheet, new Map());
  const cache = matrices.get(sheet);
  const previous = cache.get(key);
  if (name === "RANDARRAY" && synchronizing.has(sheet) && previous && !previous.blocked)
    return { reuse: previous.data };
  cache.delete(key);
  return (data, blocked = false) => {
    const failed = data === null;
    const scalar = data === undefined;
    cache.set(key, {
      source, data: data ?? [], blocked: blocked || failed || scalar, failed, scalar,
      top: address.row + 1, left: address.col + 1,
    });
  };
}

// Retain the master when a live calculation has collapsed to a scalar
// or failed. A blocked spill and an absent cache cannot certify a resize.
export function singleCellMaster(sheet, cell, result) {
  if (result == null) return false;
  const entry = matrices.get(sheet)?.get(cell.row + ":" + cell.col);
  if (entry?.source === cell.formula && entry?.scalar && cell.excelArray?.formula === cell.formula)
    return !result?.error;
  return !!result?.error && ((entry?.failed && entry.source === cell.formula) || matrixFormula(cell.formula));
}

// Project only the derived cells into HyperFormula, never the workbook model.
// This lets references to followers participate in the dependency graph,
// while saving still writes one master formula per array.
export function syncArrayDependents(hf, model, edited) {
  if (!hf || !model?.sheets) return;
  settleReferences(hf);
  if (edited) {
    const { sheet, row, col } = edited;
    for (const [key, entry] of matrices.get(sheet) || []) {
      const i = row - entry.top,
        j = col - entry.left;
      if (
        i < 0 ||
        j < 0 ||
        (!i && !j) ||
        i >= entry.data.length ||
        j >= entry.data[0].length ||
        sheet.cells[key]?.formula !== entry.source
      )
        continue;
      const a = { sheet: hf.getSheetId(sheet.name), row: entry.top - 1, col: entry.left - 1 };
      const formula = hf.getCellFormula(a);
      if (formula) hf.setCellContents(a, [[formula]]);
      break;
    }
  }
  if (!model.sheets.some((s) => matrices.has(s)) && !injected.has(hf)) return;
  for (let round = 0; ; round++) {
    const sheets = model.sheets.filter((s) => matrices.has(s));
    const maxDepth = sheets.reduce((n, s) => n + matrices.get(s).size, 0) + 1;
    const prev = injected.get(hf) || new Map(),
      next = new Map(),
      rectangles = new Map(),
      changes = [];
    for (const sheet of sheets) {
      const id = hf.getSheetId(sheet.name);
      if (id == null) continue;
      for (const [key, entry] of matrices.get(sheet)) {
        if (entry.blocked || sheet.cells[key]?.formula !== entry.source) continue;
        rectangles.set(id + ":" + (entry.top - 1) + ":" + (entry.left - 1), {
          width: entry.data[0].length, height: entry.data.length,
        });
        entry.data.forEach((line, i) =>
          line.forEach((value, j) => {
            if (!i && !j) return;
            const row = entry.top + i - 1,
              col = entry.left + j - 1;
            const at = { sheet: id, row, col };
            const ref = id + ":" + row + ":" + col;
            const code = errorCode(value);
            const raw = code ? engineLiteral({ error: code }) : typeof value === "string" ? "'" + value : value;
            next.set(ref, { at, raw, sheet });
            if (prev.get(ref)?.raw !== raw) changes.push([at, raw]);
          }),
        );
      }
    }
    for (const [ref, { at, sheet }] of prev) {
      if (next.has(ref)) continue;
      const actual = sheet.cells[at.row + 1 + ":" + (at.col + 1)];
      if (!actual?.formula && (actual?.raw == null || actual.raw === "")) changes.push([at, null]);
    }
    if (!changes.length) {
      setSpillDependencies(hf, rectangles);
      return;
    }
    if (round >= maxDepth) throw new Error("Circular array references");
    sheets.forEach((s) => synchronizing.add(s));
    try {
      hf.batch(() => {
        for (const [at, raw] of changes) hf.setCellContents(at, [[raw]]);
      });
      settleReferences(hf);
      injected.set(hf, next);
    } finally {
      sheets.forEach((s) => synchronizing.delete(s));
    }
  }
}

const blank = (v) => v == null || typeof v === "symbol";
export function trimMatrix(data, rows, cols, invalid) {
  if (!(rows >= 0 && rows <= 3 && cols >= 0 && cols <= 3)) return invalid;
  let t = 0,
    b = data.length - 1,
    l = 0,
    r = (data[0]?.length || 0) - 1;
  if (rows & 1) while (t <= b && data[t].every(blank)) t++;
  if (rows & 2) while (t <= b && data[b].every(blank)) b--;
  if (cols & 1) while (l <= r && data.every((row) => blank(row[l]))) l++;
  if (cols & 2) while (l <= r && data.every((row) => blank(row[r]))) r--;
  if (b < t || r < l) return invalid;
  return data.slice(t, b + 1).map((row) => row.slice(l, r + 1).map((x) => (blank(x) ? 0 : x)));
}

export { groupedMatrix } from "./grouping.js";
