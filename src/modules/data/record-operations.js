import { storedScalar } from "../workbook/cell-content.js";
import { intersectingSpills } from "../formula/excel-arrays.js";
import { writableRange } from "../workbook/write-policy.js";

// A selection identifies fields. The owning ListObject defines the record
// width, the header and the last data row, even across empty records.
export function recordScope(sheet, selection, hasHeader, { columns = false, deduplicate = false } = {}) {
  const tables = (sheet.tables || []).filter(
    ({ range: r, pivotSource, pivotNative }) =>
      r &&
      !pivotSource &&
      !pivotNative &&
      r.left <= selection.right &&
      r.right >= selection.left &&
      r.top <= selection.bottom &&
      r.bottom >= selection.top,
  );
  const table = tables[0];
  let range = { ...selection },
    last = selection.bottom;
  if (table) {
    const r = table.range;
    if (
      columns ||
      tables.length > 1 ||
      selection.left < r.left ||
      selection.right > r.right ||
      selection.top < r.top ||
      selection.bottom > r.bottom
    )
      return { error: "テーブルの内側で行単位の範囲を選択してください。" };
    const end = r.bottom - (table.showTotalsRow ? 1 : 0);
    // Removing duplicates only compares the selected rows. The rest of
    // the table (including its totals) follows the retained records.
    range = {
      ...selection,
      left: r.left,
      right: r.right,
      top: deduplicate ? selection.top : r.top,
      bottom: deduplicate ? r.bottom : end,
    };
    last = deduplicate ? Math.min(selection.bottom, end) : end;
    hasHeader = table.showHeaderRow !== false && range.top === r.top;
  }
  const body = { ...range };
  if (hasHeader) body[columns ? "left" : "top"]++;
  return { table, range, body, last, hasHeader, columns, deduplicate };
}

export function recordConflict(sheet, scope) {
  if (scope.error) return scope.error;
  if ((!scope.deduplicate && !writableRange(sheet, null, "allowSort")) || !writableRange(sheet, scope.body))
    return "保護されたシートのロックされたセルは移動できません。";
  // Even a complete spill cannot be permuted as independent records.
  for (const { data } of intersectingSpills(sheet, scope.body)) {
    if (data.length > 1 || data[0].length > 1)
      return "配列の結果を含む範囲では並べ替えや重複の削除はできません。";
  }
  return "";
}

export function recordSlots(sheet, { body, columns, deduplicate }) {
  const first = columns ? body.left : body.top,
    last = columns ? body.right : body.bottom;
  const axis = columns ? sheet.columns : sheet.rows;
  const slots = [];
  for (let i = first; i <= last; i++) {
    // Sorting has fixed hidden slots. Compaction keeps the first occurrence
    // in record order and never transfers visibility or axis formatting.
    if (deduplicate || !axis[i - 1]?.hidden) slots.push(i);
  }
  return slots;
}

function invariant(ok) {
  if (!ok) throw new Error("操作後のデータが移動計画と一致しないため、変更を取り消しました。");
}

function same(a, b) {
  return a === b || JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
}

function sameRecord(a, b, dy, dx, shift) {
  if (!a || !b) return !a && !b;
  if (a.formula) {
    if (b.formula !== (dy || dx ? shift(a.formula, dy, dx) : a.formula)) return false;
  } else if (b.formula || !same(storedScalar(a), storedScalar(b))) return false;
  return [
    "note",
    "hyperlink",
    "protection",
    "numFmt",
    "validation",
    "comment",
    "richText",
    "phonetics",
    "excelFeature",
  ].every((k) => same(a[k], b[k]));
}

// The history snapshot is the sole source. No read is allowed to observe
// a previous destination. Check the permutation (or stable subsequence)
// and then verify the materialized cells, including the untouched fringe.
export function moveRecords(sheet, before, scope, sources, write, shift, finish, resizeTotal) {
  const { body, columns, deduplicate, table } = scope;
  const slots = recordSlots(before, scope);
  const available = new Set(slots);
  const removed = slots.length - sources.length;
  invariant(deduplicate ? removed >= 0 : removed === 0);
  sources.forEach((src, i) => {
    invariant(available.delete(src) && (!deduplicate || !i || sources[i - 1] < src));
  });
  if (deduplicate) {
    // Unselected records below a partial selection and the totals row
    // can shift up, but none of them may be removed as duplicates.
    for (const dropped of available) invariant(dropped <= scope.last);
    invariant(sources[0] === slots[0]);
  }
  const first = columns ? body.top : body.left,
    last = columns ? body.bottom : body.right;
  const totals = deduplicate && removed && table?.showTotalsRow;
  const compaction = totals && { area: table.range, first: body.top, sources };
  const totalFields = new Map();
  if (totals) {
    for (const [index, field] of (table.columns || []).entries()) {
      if (!field.totalsRowFormula) continue;
      // Custom totals have two representations. Bind both to the live
      // source cell when resizing, even if the file's old definition
      // predates a manual edit. Do not alter an untouched table.
      const source = before.cells[body.bottom + ":" + (table.range.left + index)];
      const formula = source?.formula || "=" + field.totalsRowFormula.replace(/^=/, "");
      totalFields.set(index, resizeTotal(formula, compaction).slice(1));
    }
  }
  const changes = new Map();
  for (const [i, target] of slots.entries()) {
    const src = sources[i];
    if (src === target) continue;
    for (let field = first; field <= last; field++) {
      const [row, col] = columns ? [field, target] : [target, field];
      const delta = src == null ? 0 : target - src,
        dy = columns ? 0 : delta,
        dx = columns ? delta : 0;
      const source = src == null ? null : before.cells[row - dy + ":" + (col - dx)];
      if (totals && src === body.bottom && source?.formula) {
        const formula = resizeTotal(source.formula, compaction);
        const total = { ...source, row, col, formula, raw: formula };
        changes.set(row + ":" + col, { source: total, dy: 0, dx: 0 });
        write(sheet, row, col, { ...total }, 0, 0);
        continue;
      }
      changes.set(row + ":" + col, { source, dy, dx });
      write(sheet, row, col, source && { ...source }, dy, dx);
    }
  }
  for (const [index, formula] of totalFields) table.columns[index].totalsRowFormula = formula;
  finish?.();
  for (const [index, formula] of totalFields) {
    invariant(table.columns[index].totalsRowFormula === formula);
    const cell = sheet.cells[table.range.bottom + ":" + (table.range.left + index)];
    if (cell?.formula) invariant(cell.formula === "=" + formula);
  }
  invariant(same(before.rows, sheet.rows) && same(before.columns, sheet.columns));
  invariant(before.tables.length === (sheet.tables?.length ?? 0));
  before.tables.forEach((old, i) => {
    const next = sheet.tables[i],
      r = old.range;
    const expected = next === table && removed ? { ...r, bottom: r.bottom - removed } : r;
    invariant(next.name === old.name && same(next.range, expected));
  });
  for (const [key, { source, dy, dx }] of changes) {
    const dest = sheet.cells[key];
    invariant((!dest || key === dest.row + ":" + dest.col) && sameRecord(source, dest, dy, dx, shift));
  }
  for (const key in before.cells)
    if (!changes.has(key)) invariant(sameRecord(before.cells[key], sheet.cells[key], 0, 0, shift));
  for (const key in sheet.cells) invariant(changes.has(key) || Object.hasOwn(before.cells, key));
}
